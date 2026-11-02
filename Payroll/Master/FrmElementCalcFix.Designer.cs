namespace SWOT_MFG
{
    partial class FrmElementCalcFix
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmElementCalcFix));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblElementCode = new System.Windows.Forms.Label();
            this.TxtElementCode = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblInsertRow = new System.Windows.Forms.Label();
            this.LblDeleteRow = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.TbCtrlLeaveCalender = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.TxtEligibleAmount = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.lbhelp = new System.Windows.Forms.Label();
            this.txtRevisionDate = new System.Windows.Forms.TextBox();
            this.txtRevisionNo = new System.Windows.Forms.TextBox();
            this.chkRevision = new System.Windows.Forms.CheckBox();
            this.txtElementName = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrdElementCalcFix = new SWOT_MFG.DataGridViewEx();
            this.Description = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveDate = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.DayName = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Column1 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.Column5 = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.grpRevision = new System.Windows.Forms.GroupBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblEleHlp = new System.Windows.Forms.Label();
            this.TxtSElementName = new System.Windows.Forms.TextBox();
            this.GrdSElementCode = new SWOT_MFG.DataGridViewEx();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSElementCode = new System.Windows.Forms.Label();
            this.TxtSElementCode = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.CalenderYear = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.TbCtrlLeaveCalender.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdElementCalcFix)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSElementCode)).BeginInit();
            this.SuspendLayout();
            // 
            // LblElementCode
            // 
            this.LblElementCode.AutoSize = true;
            this.LblElementCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblElementCode.Location = new System.Drawing.Point(42, 23);
            this.LblElementCode.Name = "LblElementCode";
            this.LblElementCode.Size = new System.Drawing.Size(91, 15);
            this.LblElementCode.TabIndex = 2;
            this.LblElementCode.Text = "Element Code :";
            // 
            // TxtElementCode
            // 
            this.TxtElementCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtElementCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtElementCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtElementCode.Location = new System.Drawing.Point(137, 23);
            this.TxtElementCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtElementCode.MaxLength = 4;
            this.TxtElementCode.Name = "TxtElementCode";
            this.TxtElementCode.Size = new System.Drawing.Size(87, 21);
            this.TxtElementCode.TabIndex = 0;
            this.TxtElementCode.Tag = "S Element Code";
            this.TxtElementCode.DoubleClick += new System.EventHandler(this.TxtElementCode_DoubleClick);
            this.TxtElementCode.Enter += new System.EventHandler(this.TxtElementCode_Enter);
            this.TxtElementCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtElementCode_KeyDown);
            this.TxtElementCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtElementCode_KeyPress);
            this.TxtElementCode.Leave += new System.EventHandler(this.TxtElementCode_Leave);
            this.TxtElementCode.Validated += new System.EventHandler(this.TxtElementCode_Validated);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(378, 25);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 3;
            this.LblS1.Text = "*";
            // 
            // LblInsertRow
            // 
            this.LblInsertRow.AutoSize = true;
            this.LblInsertRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsertRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsertRow.Location = new System.Drawing.Point(405, 85);
            this.LblInsertRow.Name = "LblInsertRow";
            this.LblInsertRow.Size = new System.Drawing.Size(137, 15);
            this.LblInsertRow.TabIndex = 6;
            this.LblInsertRow.Text = "Press F3 For Insert Row";
            this.LblInsertRow.Visible = false;
            // 
            // LblDeleteRow
            // 
            this.LblDeleteRow.AutoSize = true;
            this.LblDeleteRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeleteRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDeleteRow.Location = new System.Drawing.Point(737, 85);
            this.LblDeleteRow.Name = "LblDeleteRow";
            this.LblDeleteRow.Size = new System.Drawing.Size(143, 15);
            this.LblDeleteRow.TabIndex = 7;
            this.LblDeleteRow.Text = "Press F2 For Delete Row";
            this.LblDeleteRow.Visible = false;
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(80, 85);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(105, 15);
            this.LblHelp1.TabIndex = 5;
            this.LblHelp1.Text = "Press F1 For Help";
            this.LblHelp1.Visible = false;
            // 
            // TbCtrlLeaveCalender
            // 
            this.TbCtrlLeaveCalender.Controls.Add(this.Add);
            this.TbCtrlLeaveCalender.Controls.Add(this.Edit);
            this.TbCtrlLeaveCalender.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlLeaveCalender.Location = new System.Drawing.Point(-4, -3);
            this.TbCtrlLeaveCalender.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TbCtrlLeaveCalender.Name = "TbCtrlLeaveCalender";
            this.TbCtrlLeaveCalender.SelectedIndex = 0;
            this.TbCtrlLeaveCalender.Size = new System.Drawing.Size(970, 536);
            this.TbCtrlLeaveCalender.TabIndex = 0;
            this.TbCtrlLeaveCalender.SelectedIndexChanged += new System.EventHandler(this.TbCtrlLeaveCalender_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Add.Controls.Add(this.TxtEligibleAmount);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.lbhelp);
            this.Add.Controls.Add(this.txtRevisionDate);
            this.Add.Controls.Add(this.txtRevisionNo);
            this.Add.Controls.Add(this.chkRevision);
            this.Add.Controls.Add(this.txtElementName);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.LblInsertRow);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.LblDeleteRow);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Controls.Add(this.TxtElementCode);
            this.Add.Controls.Add(this.LblElementCode);
            this.Add.Controls.Add(this.GrdElementCalcFix);
            this.Add.Controls.Add(this.grpRevision);
            this.Add.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(962, 508);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // TxtEligibleAmount
            // 
            this.TxtEligibleAmount.BackColor = System.Drawing.Color.White;
            this.TxtEligibleAmount.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEligibleAmount.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEligibleAmount.Location = new System.Drawing.Point(137, 52);
            this.TxtEligibleAmount.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEligibleAmount.Name = "TxtEligibleAmount";
            this.TxtEligibleAmount.Size = new System.Drawing.Size(87, 21);
            this.TxtEligibleAmount.TabIndex = 17;
            this.TxtEligibleAmount.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtEligibleAmount.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEligibleAmount_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(34, 52);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(99, 15);
            this.label2.TabIndex = 16;
            this.label2.Text = "Eligible Amount :";
            // 
            // lbhelp
            // 
            this.lbhelp.AutoSize = true;
            this.lbhelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbhelp.ForeColor = System.Drawing.Color.Blue;
            this.lbhelp.Location = new System.Drawing.Point(394, 26);
            this.lbhelp.Name = "lbhelp";
            this.lbhelp.Size = new System.Drawing.Size(105, 15);
            this.lbhelp.TabIndex = 15;
            this.lbhelp.Text = "Press F1 For Help";
            this.lbhelp.Visible = false;
            // 
            // txtRevisionDate
            // 
            this.txtRevisionDate.BackColor = System.Drawing.SystemColors.Window;
            this.txtRevisionDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRevisionDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRevisionDate.Location = new System.Drawing.Point(810, 23);
            this.txtRevisionDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtRevisionDate.MaxLength = 4;
            this.txtRevisionDate.Name = "txtRevisionDate";
            this.txtRevisionDate.Size = new System.Drawing.Size(70, 21);
            this.txtRevisionDate.TabIndex = 7;
            this.txtRevisionDate.Tag = "";
            this.txtRevisionDate.Visible = false;
            // 
            // txtRevisionNo
            // 
            this.txtRevisionNo.BackColor = System.Drawing.SystemColors.Window;
            this.txtRevisionNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRevisionNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRevisionNo.Location = new System.Drawing.Point(761, 23);
            this.txtRevisionNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtRevisionNo.MaxLength = 2;
            this.txtRevisionNo.Name = "txtRevisionNo";
            this.txtRevisionNo.Size = new System.Drawing.Size(51, 21);
            this.txtRevisionNo.TabIndex = 6;
            this.txtRevisionNo.Tag = "";
            this.txtRevisionNo.Visible = false;
            // 
            // chkRevision
            // 
            this.chkRevision.AutoSize = true;
            this.chkRevision.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chkRevision.Location = new System.Drawing.Point(671, 23);
            this.chkRevision.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.chkRevision.Name = "chkRevision";
            this.chkRevision.Size = new System.Drawing.Size(73, 19);
            this.chkRevision.TabIndex = 5;
            this.chkRevision.Text = "Revision";
            this.chkRevision.UseVisualStyleBackColor = true;
            this.chkRevision.Visible = false;
            this.chkRevision.CheckedChanged += new System.EventHandler(this.chkRevision_CheckedChanged);
            // 
            // txtElementName
            // 
            this.txtElementName.BackColor = System.Drawing.SystemColors.Window;
            this.txtElementName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtElementName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtElementName.Location = new System.Drawing.Point(224, 23);
            this.txtElementName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtElementName.MaxLength = 4;
            this.txtElementName.Name = "txtElementName";
            this.txtElementName.Size = new System.Drawing.Size(149, 21);
            this.txtElementName.TabIndex = 1;
            this.txtElementName.Tag = "S Element Name";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(390, 464);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 3;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(821, 483);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(109, 15);
            this.label1.TabIndex = 8;
            this.label1.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(490, 464);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 4;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrdElementCalcFix
            // 
            this.GrdElementCalcFix.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdElementCalcFix.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdElementCalcFix.ColumnHeadersHeight = 45;
            this.GrdElementCalcFix.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdElementCalcFix.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Description,
            this.LeaveType,
            this.LeaveDate,
            this.DayName,
            this.Column1,
            this.Column2,
            this.Column5});
            this.GrdElementCalcFix.GridColor = System.Drawing.Color.Black;
            this.GrdElementCalcFix.Location = new System.Drawing.Point(9, 103);
            this.GrdElementCalcFix.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdElementCalcFix.Name = "GrdElementCalcFix";
            this.GrdElementCalcFix.RowHeadersWidth = 70;
            this.GrdElementCalcFix.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdElementCalcFix.Size = new System.Drawing.Size(945, 352);
            this.GrdElementCalcFix.TabIndex = 2;
            this.GrdElementCalcFix.Tag = "SSSOOSS";
            this.GrdElementCalcFix.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdElementCalcFix_CellContentClick);
            this.GrdElementCalcFix.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdElementCalcFix_CellDoubleClick);
            this.GrdElementCalcFix.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdElementCalcFix_CellEnter);
            this.GrdElementCalcFix.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdElementCalcFix_CellLeave);
            this.GrdElementCalcFix.CellValidated += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdElementCalcFix_CellValidated);
            this.GrdElementCalcFix.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdElementCalcFix_RowsAdded);
            this.GrdElementCalcFix.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdElementCalcFix_KeyDown);
            this.GrdElementCalcFix.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdElementCalcFix_KeyPress);
            // 
            // Description
            // 
            this.Description.HeaderText = "Element Code";
            this.Description.MaxInputLength = 200;
            this.Description.Name = "Description";
            this.Description.ReadOnly = true;
            this.Description.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // LeaveType
            // 
            this.LeaveType.HeaderText = "Element Name";
            this.LeaveType.Name = "LeaveType";
            this.LeaveType.ReadOnly = true;
            this.LeaveType.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.LeaveType.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveType.Width = 165;
            // 
            // LeaveDate
            // 
            this.LeaveDate.HeaderText = "Percentage / Amount";
            this.LeaveDate.Items.AddRange(new object[] {
            "Percentage",
            "Amount"});
            this.LeaveDate.Name = "LeaveDate";
            this.LeaveDate.Resizable = System.Windows.Forms.DataGridViewTriState.False;
            this.LeaveDate.Width = 125;
            // 
            // DayName
            // 
            this.DayName.DecimalLength = 2;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F2";
            this.DayName.DefaultCellStyle = dataGridViewCellStyle2;
            this.DayName.HeaderText = "Value";
            this.DayName.Name = "DayName";
            this.DayName.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.DayName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DayName.Width = 125;
            // 
            // Column1
            // 
            this.Column1.DecimalLength = 2;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F2";
            this.Column1.DefaultCellStyle = dataGridViewCellStyle3;
            this.Column1.HeaderText = "Eligible Amount";
            this.Column1.Name = "Column1";
            this.Column1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column1.Width = 125;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Actual / Earned";
            this.Column2.Items.AddRange(new object[] {
            "Actual ",
            "Earned"});
            this.Column2.Name = "Column2";
            this.Column2.Resizable = System.Windows.Forms.DataGridViewTriState.False;
            this.Column2.Width = 105;
            // 
            // Column5
            // 
            this.Column5.HeaderText = "+/-";
            this.Column5.Items.AddRange(new object[] {
            "+",
            "-"});
            this.Column5.Name = "Column5";
            this.Column5.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column5.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // grpRevision
            // 
            this.grpRevision.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.grpRevision.Location = new System.Drawing.Point(747, 7);
            this.grpRevision.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.grpRevision.Name = "grpRevision";
            this.grpRevision.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.grpRevision.Size = new System.Drawing.Size(158, 47);
            this.grpRevision.TabIndex = 14;
            this.grpRevision.TabStop = false;
            this.grpRevision.Text = "Revision";
            this.grpRevision.Visible = false;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Edit.Controls.Add(this.LblEleHlp);
            this.Edit.Controls.Add(this.TxtSElementName);
            this.Edit.Controls.Add(this.GrdSElementCode);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.LblSElementCode);
            this.Edit.Controls.Add(this.TxtSElementCode);
            this.Edit.Controls.Add(this.LblHelp);
            this.Edit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(962, 508);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // LblEleHlp
            // 
            this.LblEleHlp.AutoSize = true;
            this.LblEleHlp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEleHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblEleHlp.Location = new System.Drawing.Point(436, 19);
            this.LblEleHlp.Name = "LblEleHlp";
            this.LblEleHlp.Size = new System.Drawing.Size(105, 15);
            this.LblEleHlp.TabIndex = 7;
            this.LblEleHlp.Text = "Press F1 For Help";
            this.LblEleHlp.Visible = false;
            // 
            // TxtSElementName
            // 
            this.TxtSElementName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSElementName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSElementName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSElementName.Location = new System.Drawing.Point(305, 15);
            this.TxtSElementName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSElementName.MaxLength = 50;
            this.TxtSElementName.Name = "TxtSElementName";
            this.TxtSElementName.Size = new System.Drawing.Size(127, 21);
            this.TxtSElementName.TabIndex = 1;
            this.TxtSElementName.Tag = "";
            // 
            // GrdSElementCode
            // 
            this.GrdSElementCode.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle4.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle4.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle4.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle4.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle4.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSElementCode.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle4;
            this.GrdSElementCode.ColumnHeadersHeight = 40;
            this.GrdSElementCode.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSElementCode.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.CalenderYear,
            this.Column3,
            this.Column4,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSElementCode.GridColor = System.Drawing.Color.Black;
            this.GrdSElementCode.Location = new System.Drawing.Point(107, 47);
            this.GrdSElementCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdSElementCode.Name = "GrdSElementCode";
            this.GrdSElementCode.RowHeadersWidth = 70;
            this.GrdSElementCode.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSElementCode.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSElementCode.Size = new System.Drawing.Size(723, 325);
            this.GrdSElementCode.TabIndex = 3;
            this.GrdSElementCode.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSElementCode_CellContentClick);
            this.GrdSElementCode.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSLeaveCalender_RowsAdded);
            this.GrdSElementCode.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSLeaveCalender_RowsRemoved);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(691, 8);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSElementCode
            // 
            this.LblSElementCode.AutoSize = true;
            this.LblSElementCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSElementCode.Location = new System.Drawing.Point(143, 15);
            this.LblSElementCode.Name = "LblSElementCode";
            this.LblSElementCode.Size = new System.Drawing.Size(91, 15);
            this.LblSElementCode.TabIndex = 3;
            this.LblSElementCode.Text = "Element Code :";
            // 
            // TxtSElementCode
            // 
            this.TxtSElementCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSElementCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSElementCode.Location = new System.Drawing.Point(237, 15);
            this.TxtSElementCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSElementCode.Name = "TxtSElementCode";
            this.TxtSElementCode.Size = new System.Drawing.Size(68, 21);
            this.TxtSElementCode.TabIndex = 0;
            this.TxtSElementCode.TextChanged += new System.EventHandler(this.TxtSElementCode_TextChanged);
            this.TxtSElementCode.DoubleClick += new System.EventHandler(this.TxtSElementCode_DoubleClick);
            this.TxtSElementCode.Enter += new System.EventHandler(this.TxtSElementCode_Enter);
            this.TxtSElementCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSElementCode_KeyDown);
            this.TxtSElementCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSElementCode_KeyPress);
            this.TxtSElementCode.Leave += new System.EventHandler(this.TxtSElementCode_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(403, 15);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // CalenderYear
            // 
            this.CalenderYear.DataPropertyName = "ElementCode";
            this.CalenderYear.HeaderText = "Element Code";
            this.CalenderYear.Name = "CalenderYear";
            this.CalenderYear.ReadOnly = true;
            this.CalenderYear.Width = 120;
            // 
            // Column3
            // 
            this.Column3.DataPropertyName = "Description";
            this.Column3.HeaderText = "Element Name";
            this.Column3.Name = "Column3";
            this.Column3.ReadOnly = true;
            this.Column3.Width = 250;
            // 
            // Column4
            // 
            this.Column4.DataPropertyName = "RevisionNo";
            this.Column4.HeaderText = "Revision";
            this.Column4.Name = "Column4";
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEdit.ToolTipText = "Edit";
            this.GrdEdit.Width = 80;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDelete.ToolTipText = "Delete";
            this.GrdDelete.Width = 80;
            // 
            // FrmElementCalcFix
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(964, 532);
            this.Controls.Add(this.TbCtrlLeaveCalender);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmElementCalcFix";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Element Calculation Procedure";
            this.Activated += new System.EventHandler(this.FrmElementCalcFix_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmElementCalcFix_FormClosing);
            this.Load += new System.EventHandler(this.FrmElementCalcFix_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmElementCalcFix_KeyPress);
            this.TbCtrlLeaveCalender.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdElementCalcFix)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSElementCode)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblElementCode;
        private System.Windows.Forms.TextBox TxtElementCode;
        private DataGridViewEx GrdElementCalcFix;
        private System.Windows.Forms.Label LblInsertRow;
        private System.Windows.Forms.Label LblDeleteRow;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TabControl TbCtrlLeaveCalender;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TabPage Edit;
        private DataGridViewEx GrdSElementCode;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSElementCode;
        private System.Windows.Forms.TextBox TxtSElementCode;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox txtElementName;
        private System.Windows.Forms.TextBox txtRevisionDate;
        private System.Windows.Forms.TextBox txtRevisionNo;
        private System.Windows.Forms.CheckBox chkRevision;
        private System.Windows.Forms.GroupBox grpRevision;
        private System.Windows.Forms.TextBox TxtSElementName;
        private System.Windows.Forms.Label lbhelp;
        private System.Windows.Forms.Label LblEleHlp;
        private System.Windows.Forms.DataGridViewTextBoxColumn Description;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveType;
        private System.Windows.Forms.DataGridViewComboBoxColumn LeaveDate;
        private TNumEditDataGridViewColumn DayName;
        private TNumEditDataGridViewColumn Column1;
        private System.Windows.Forms.DataGridViewComboBoxColumn Column2;
        private System.Windows.Forms.DataGridViewComboBoxColumn Column5;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtEligibleAmount;
        private System.Windows.Forms.DataGridViewTextBoxColumn CalenderYear;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column3;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}

