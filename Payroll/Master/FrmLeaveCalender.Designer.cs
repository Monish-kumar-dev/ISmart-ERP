namespace SWOT_MFG
{
    partial class FrmLeaveCalender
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLeaveCalender));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblCalenderYear = new System.Windows.Forms.Label();
            this.TxtCalenderYear = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblInsertRow = new System.Windows.Forms.Label();
            this.LblDeleteRow = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.TbCtrlLeaveCalender = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrdLeaveCalender = new SWOT_MFG.DataGridViewEx();
            this.Description = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveType = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.LeaveDate = new SWOT_MFG.CalendarColumn();
            this.DayName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdSLeaveCalender = new SWOT_MFG.DataGridViewEx();
            this.CalenderYear = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSCalenderYear = new System.Windows.Forms.Label();
            this.TxtSCalenderYear = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.CmpState = new System.Windows.Forms.ComboBox();
            this.Txtstate = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TbCtrlLeaveCalender.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLeaveCalender)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSLeaveCalender)).BeginInit();
            this.SuspendLayout();
            // 
            // LblCalenderYear
            // 
            this.LblCalenderYear.AutoSize = true;
            this.LblCalenderYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCalenderYear.Location = new System.Drawing.Point(67, 14);
            this.LblCalenderYear.Name = "LblCalenderYear";
            this.LblCalenderYear.Size = new System.Drawing.Size(127, 15);
            this.LblCalenderYear.TabIndex = 2;
            this.LblCalenderYear.Text = "Leave Calender Year :";
            // 
            // TxtCalenderYear
            // 
            this.TxtCalenderYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCalenderYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCalenderYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCalenderYear.Location = new System.Drawing.Point(197, 14);
            this.TxtCalenderYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCalenderYear.MaxLength = 4;
            this.TxtCalenderYear.Name = "TxtCalenderYear";
            this.TxtCalenderYear.Size = new System.Drawing.Size(88, 21);
            this.TxtCalenderYear.TabIndex = 0;
            this.TxtCalenderYear.Tag = "N Leave Calender Year";
            this.TxtCalenderYear.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCalenderYear_KeyDown);
            this.TxtCalenderYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCalenderYear_KeyPress);
            this.TxtCalenderYear.Validated += new System.EventHandler(this.TxtCalenderYear_Validated);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(288, 15);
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
            this.LblInsertRow.Location = new System.Drawing.Point(304, 48);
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
            this.LblDeleteRow.Location = new System.Drawing.Point(574, 48);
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
            this.LblHelp1.Location = new System.Drawing.Point(68, 48);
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
            this.TbCtrlLeaveCalender.Size = new System.Drawing.Size(767, 536);
            this.TbCtrlLeaveCalender.TabIndex = 2;
            this.TbCtrlLeaveCalender.SelectedIndexChanged += new System.EventHandler(this.TbCtrlLeaveCalender_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Add.Controls.Add(this.CmpState);
            this.Add.Controls.Add(this.Txtstate);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.LblInsertRow);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.LblDeleteRow);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Controls.Add(this.TxtCalenderYear);
            this.Add.Controls.Add(this.LblCalenderYear);
            this.Add.Controls.Add(this.GrdLeaveCalender);
            this.Add.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(759, 508);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(272, 464);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 9;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(619, 483);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(372, 464);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 3;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrdLeaveCalender
            // 
            this.GrdLeaveCalender.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdLeaveCalender.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdLeaveCalender.ColumnHeadersHeight = 35;
            this.GrdLeaveCalender.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdLeaveCalender.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Description,
            this.LeaveType,
            this.LeaveDate,
            this.DayName});
            this.GrdLeaveCalender.GridColor = System.Drawing.Color.Black;
            this.GrdLeaveCalender.Location = new System.Drawing.Point(14, 69);
            this.GrdLeaveCalender.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdLeaveCalender.Name = "GrdLeaveCalender";
            this.GrdLeaveCalender.RowHeadersWidth = 75;
            this.GrdLeaveCalender.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdLeaveCalender.Size = new System.Drawing.Size(730, 384);
            this.GrdLeaveCalender.TabIndex = 1;
            this.GrdLeaveCalender.Tag = "SSSS";
            this.GrdLeaveCalender.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLeaveCalender_CellDoubleClick);
            this.GrdLeaveCalender.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLeaveCalender_CellEnter);
            this.GrdLeaveCalender.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLeaveCalender_CellLeave);
            this.GrdLeaveCalender.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdLeaveCalender_RowsAdded);
            this.GrdLeaveCalender.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdLeaveCalender_KeyDown);
            this.GrdLeaveCalender.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdLeaveCalender_KeyPress);
            // 
            // Description
            // 
            this.Description.HeaderText = "Description";
            this.Description.MaxInputLength = 200;
            this.Description.Name = "Description";
            this.Description.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Description.Width = 200;
            // 
            // LeaveType
            // 
            this.LeaveType.DisplayStyle = System.Windows.Forms.DataGridViewComboBoxDisplayStyle.Nothing;
            this.LeaveType.HeaderText = "Leave Type";
            this.LeaveType.Items.AddRange(new object[] {
            "General",
            "Optional"});
            this.LeaveType.Name = "LeaveType";
            this.LeaveType.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.LeaveType.Width = 150;
            // 
            // LeaveDate
            // 
            this.LeaveDate.HeaderText = "Leave Date";
            this.LeaveDate.Name = "LeaveDate";
            this.LeaveDate.Width = 125;
            // 
            // DayName
            // 
            this.DayName.HeaderText = "Day Name";
            this.DayName.Name = "DayName";
            this.DayName.ReadOnly = true;
            this.DayName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DayName.Width = 150;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Edit.Controls.Add(this.GrdSLeaveCalender);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.LblSCalenderYear);
            this.Edit.Controls.Add(this.TxtSCalenderYear);
            this.Edit.Controls.Add(this.LblHelp);
            this.Edit.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(759, 508);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // GrdSLeaveCalender
            // 
            this.GrdSLeaveCalender.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle6.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle6.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle6.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle6.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle6.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle6.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSLeaveCalender.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle6;
            this.GrdSLeaveCalender.ColumnHeadersHeight = 40;
            this.GrdSLeaveCalender.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSLeaveCalender.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.CalenderYear,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSLeaveCalender.GridColor = System.Drawing.Color.Black;
            this.GrdSLeaveCalender.Location = new System.Drawing.Point(138, 76);
            this.GrdSLeaveCalender.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdSLeaveCalender.Name = "GrdSLeaveCalender";
            this.GrdSLeaveCalender.RowHeadersWidth = 70;
            this.GrdSLeaveCalender.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSLeaveCalender.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSLeaveCalender.Size = new System.Drawing.Size(496, 387);
            this.GrdSLeaveCalender.TabIndex = 1;
            this.GrdSLeaveCalender.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSLeaveCalender_CellContentClick);
            this.GrdSLeaveCalender.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSLeaveCalender_RowsAdded);
            this.GrdSLeaveCalender.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSLeaveCalender_RowsRemoved);
            // 
            // CalenderYear
            // 
            this.CalenderYear.DataPropertyName = "LeaveCalanderYear";
            this.CalenderYear.HeaderText = "Calender Year";
            this.CalenderYear.Name = "CalenderYear";
            this.CalenderYear.ReadOnly = true;
            this.CalenderYear.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.CalenderYear.Width = 250;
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
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(475, 26);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSCalenderYear
            // 
            this.LblSCalenderYear.AutoSize = true;
            this.LblSCalenderYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSCalenderYear.Location = new System.Drawing.Point(157, 33);
            this.LblSCalenderYear.Name = "LblSCalenderYear";
            this.LblSCalenderYear.Size = new System.Drawing.Size(91, 15);
            this.LblSCalenderYear.TabIndex = 3;
            this.LblSCalenderYear.Text = "Calender Year :";
            // 
            // TxtSCalenderYear
            // 
            this.TxtSCalenderYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSCalenderYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSCalenderYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSCalenderYear.Location = new System.Drawing.Point(251, 33);
            this.TxtSCalenderYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSCalenderYear.MaxLength = 50;
            this.TxtSCalenderYear.Name = "TxtSCalenderYear";
            this.TxtSCalenderYear.Size = new System.Drawing.Size(99, 21);
            this.TxtSCalenderYear.TabIndex = 0;
            this.TxtSCalenderYear.Tag = "";
            this.TxtSCalenderYear.TextChanged += new System.EventHandler(this.TxtSCalenderYear_TextChanged);
            this.TxtSCalenderYear.DoubleClick += new System.EventHandler(this.TxtSCalenderYear_DoubleClick);
            this.TxtSCalenderYear.Enter += new System.EventHandler(this.TxtSCalenderYear_Enter);
            this.TxtSCalenderYear.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSCalenderYear_KeyDown);
            this.TxtSCalenderYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSCalenderYear_KeyPress);
            this.TxtSCalenderYear.Leave += new System.EventHandler(this.TxtSCalenderYear_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(354, 36);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // CmpState
            // 
            this.CmpState.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmpState.FormattingEnabled = true;
            this.CmpState.Location = new System.Drawing.Point(423, 14);
            this.CmpState.Name = "CmpState";
            this.CmpState.Size = new System.Drawing.Size(149, 23);
            this.CmpState.TabIndex = 17;
            this.CmpState.Tag = "S State";
            this.CmpState.SelectedIndexChanged += new System.EventHandler(this.CmpState_SelectedIndexChanged);
            this.CmpState.Enter += new System.EventHandler(this.CmpState_Enter);
            // 
            // Txtstate
            // 
            this.Txtstate.BackColor = System.Drawing.SystemColors.Window;
            this.Txtstate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Txtstate.Location = new System.Drawing.Point(429, 17);
            this.Txtstate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Txtstate.MaxLength = 4;
            this.Txtstate.Name = "Txtstate";
            this.Txtstate.Size = new System.Drawing.Size(130, 21);
            this.Txtstate.TabIndex = 18;
            this.Txtstate.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(587, 19);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 16;
            this.label1.Text = "*";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(379, 18);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(41, 15);
            this.label2.TabIndex = 15;
            this.label2.Text = "State :";
            // 
            // FrmLeaveCalender
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(762, 532);
            this.Controls.Add(this.TbCtrlLeaveCalender);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmLeaveCalender";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Leave Calender";
            this.Activated += new System.EventHandler(this.FrmLeaveCalender_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmLeaveCalender_FormClosing);
            this.Load += new System.EventHandler(this.FrmLeaveCalender_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmLeaveCalender_KeyPress);
            this.TbCtrlLeaveCalender.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLeaveCalender)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSLeaveCalender)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblCalenderYear;
        private System.Windows.Forms.TextBox TxtCalenderYear;
        private DataGridViewEx GrdLeaveCalender;
        private System.Windows.Forms.Label LblInsertRow;
        private System.Windows.Forms.Label LblDeleteRow;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Description;
        private System.Windows.Forms.DataGridViewComboBoxColumn LeaveType;
        private CalendarColumn LeaveDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn DayName;
        private System.Windows.Forms.TabControl TbCtrlLeaveCalender;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TabPage Edit;
        private DataGridViewEx GrdSLeaveCalender;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSCalenderYear;
        private System.Windows.Forms.TextBox TxtSCalenderYear;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.DataGridViewTextBoxColumn CalenderYear;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.ComboBox CmpState;
        private System.Windows.Forms.TextBox Txtstate;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
    }
}

