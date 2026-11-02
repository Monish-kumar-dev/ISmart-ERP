namespace SWOT_MFG
{
    partial class FrmNonWorkingSaturday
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmNonWorkingSaturday));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblDeleteRow = new System.Windows.Forms.Label();
            this.LblCalenderYear = new System.Windows.Forms.Label();
            this.TxtCalenderYear = new System.Windows.Forms.TextBox();
            this.TbCtrlLeaveCalender = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtlocationName = new System.Windows.Forms.TextBox();
            this.TxtlocationCode = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrdCalender = new SWOT_MFG.DataGridViewEx();
            this.Date = new SWOT_MFG.CalendarColumn();
            this.DayName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Particulars = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.WorkingLeave = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdSCalender = new SWOT_MFG.DataGridViewEx();
            this.CalenderYear = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSCalenderYear = new System.Windows.Forms.Label();
            this.TxtSCalenderYear = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.TbCtrlLeaveCalender.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCalender)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSCalender)).BeginInit();
            this.SuspendLayout();
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(544, 14);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 3;
            this.LblS1.Text = "*";
            this.LblS1.Click += new System.EventHandler(this.LblS1_Click);
            // 
            // LblDeleteRow
            // 
            this.LblDeleteRow.AutoSize = true;
            this.LblDeleteRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeleteRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDeleteRow.Location = new System.Drawing.Point(490, 34);
            this.LblDeleteRow.Name = "LblDeleteRow";
            this.LblDeleteRow.Size = new System.Drawing.Size(143, 15);
            this.LblDeleteRow.TabIndex = 5;
            this.LblDeleteRow.Text = "Press F2 For Delete Row";
            this.LblDeleteRow.Visible = false;
            this.LblDeleteRow.Click += new System.EventHandler(this.LblDeleteRow_Click);
            // 
            // LblCalenderYear
            // 
            this.LblCalenderYear.AutoSize = true;
            this.LblCalenderYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCalenderYear.Location = new System.Drawing.Point(341, 14);
            this.LblCalenderYear.Name = "LblCalenderYear";
            this.LblCalenderYear.Size = new System.Drawing.Size(91, 15);
            this.LblCalenderYear.TabIndex = 2;
            this.LblCalenderYear.Text = "Calender Year :";
            this.LblCalenderYear.Click += new System.EventHandler(this.LblCalenderYear_Click);
            // 
            // TxtCalenderYear
            // 
            this.TxtCalenderYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCalenderYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCalenderYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCalenderYear.Location = new System.Drawing.Point(435, 12);
            this.TxtCalenderYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCalenderYear.MaxLength = 4;
            this.TxtCalenderYear.Name = "TxtCalenderYear";
            this.TxtCalenderYear.Size = new System.Drawing.Size(103, 21);
            this.TxtCalenderYear.TabIndex = 0;
            this.TxtCalenderYear.Tag = "N Calender Year";
            this.TxtCalenderYear.TextChanged += new System.EventHandler(this.TxtCalenderYear_TextChanged);
            this.TxtCalenderYear.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCalenderYear_KeyDown);
            this.TxtCalenderYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCalenderYear_KeyPress);
            this.TxtCalenderYear.Validated += new System.EventHandler(this.TxtCalenderYear_Validated);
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
            this.TbCtrlLeaveCalender.Size = new System.Drawing.Size(755, 536);
            this.TbCtrlLeaveCalender.TabIndex = 3;
            this.TbCtrlLeaveCalender.SelectedIndexChanged += new System.EventHandler(this.TbCtrlLeaveCalender_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtlocationName);
            this.Add.Controls.Add(this.TxtlocationCode);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblDeleteRow);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.GrdCalender);
            this.Add.Controls.Add(this.LblCalenderYear);
            this.Add.Controls.Add(this.TxtCalenderYear);
            this.Add.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(747, 508);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(60, 14);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(60, 15);
            this.label1.TabIndex = 14;
            this.label1.Text = "Location :";
            // 
            // TxtlocationName
            // 
            this.TxtlocationName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtlocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtlocationName.Location = new System.Drawing.Point(128, 12);
            this.TxtlocationName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtlocationName.MaxLength = 4;
            this.TxtlocationName.Name = "TxtlocationName";
            this.TxtlocationName.Size = new System.Drawing.Size(173, 21);
            this.TxtlocationName.TabIndex = 13;
            this.TxtlocationName.Tag = "S Location";
            this.TxtlocationName.DoubleClick += new System.EventHandler(this.TxtlocationName_DoubleClick);
            this.TxtlocationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtlocationName_KeyDown);
            this.TxtlocationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtlocationName_KeyPress);
            // 
            // TxtlocationCode
            // 
            this.TxtlocationCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtlocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtlocationCode.Location = new System.Drawing.Point(128, 13);
            this.TxtlocationCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtlocationCode.MaxLength = 4;
            this.TxtlocationCode.Name = "TxtlocationCode";
            this.TxtlocationCode.Size = new System.Drawing.Size(173, 21);
            this.TxtlocationCode.TabIndex = 15;
            this.TxtlocationCode.Tag = "";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(269, 466);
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
            this.LblMandatory.Location = new System.Drawing.Point(616, 485);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            this.LblMandatory.Click += new System.EventHandler(this.LblMandatory_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(369, 466);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 3;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrdCalender
            // 
            this.GrdCalender.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdCalender.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdCalender.ColumnHeadersHeight = 35;
            this.GrdCalender.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdCalender.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Date,
            this.DayName,
            this.Particulars,
            this.WorkingLeave});
            this.GrdCalender.GridColor = System.Drawing.Color.Black;
            this.GrdCalender.Location = new System.Drawing.Point(10, 52);
            this.GrdCalender.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdCalender.Name = "GrdCalender";
            this.GrdCalender.RowHeadersWidth = 75;
            this.GrdCalender.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdCalender.Size = new System.Drawing.Size(727, 404);
            this.GrdCalender.TabIndex = 1;
            this.GrdCalender.Tag = "SSSS";
            this.GrdCalender.CellEndEdit += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdCalender_CellEndEdit);
            this.GrdCalender.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdCalender_CellEnter);
            this.GrdCalender.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdCalender_RowsAdded);
            this.GrdCalender.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdCalender_KeyDown);
            // 
            // Date
            // 
            this.Date.HeaderText = "Date";
            this.Date.Name = "Date";
            this.Date.Width = 125;
            // 
            // DayName
            // 
            this.DayName.HeaderText = "Day Name";
            this.DayName.Name = "DayName";
            this.DayName.ReadOnly = true;
            this.DayName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DayName.Width = 150;
            // 
            // Particulars
            // 
            this.Particulars.HeaderText = "Particulars";
            this.Particulars.Name = "Particulars";
            this.Particulars.ReadOnly = true;
            this.Particulars.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Particulars.Width = 200;
            // 
            // WorkingLeave
            // 
            this.WorkingLeave.DisplayStyle = System.Windows.Forms.DataGridViewComboBoxDisplayStyle.Nothing;
            this.WorkingLeave.HeaderText = "Working / Leave";
            this.WorkingLeave.Items.AddRange(new object[] {
            "Working",
            "Leave"});
            this.WorkingLeave.Name = "WorkingLeave";
            this.WorkingLeave.Width = 150;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Edit.Controls.Add(this.GrdSCalender);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.LblSCalenderYear);
            this.Edit.Controls.Add(this.TxtSCalenderYear);
            this.Edit.Controls.Add(this.LblHelp);
            this.Edit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(747, 508);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // GrdSCalender
            // 
            this.GrdSCalender.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle6.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle6.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle6.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle6.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle6.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSCalender.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle6;
            this.GrdSCalender.ColumnHeadersHeight = 40;
            this.GrdSCalender.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSCalender.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.CalenderYear,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSCalender.GridColor = System.Drawing.Color.Black;
            this.GrdSCalender.Location = new System.Drawing.Point(149, 60);
            this.GrdSCalender.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdSCalender.Name = "GrdSCalender";
            this.GrdSCalender.RowHeadersWidth = 70;
            this.GrdSCalender.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSCalender.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSCalender.Size = new System.Drawing.Size(458, 386);
            this.GrdSCalender.TabIndex = 1;
            this.GrdSCalender.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSCalender_CellContentClick);
            this.GrdSCalender.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSCalender_RowsAdded);
            this.GrdSCalender.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSCalender_RowsRemoved);
            // 
            // CalenderYear
            // 
            this.CalenderYear.HeaderText = "Calender Year";
            this.CalenderYear.Name = "CalenderYear";
            this.CalenderYear.ReadOnly = true;
            this.CalenderYear.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.CalenderYear.Width = 200;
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
            this.BtnShowAll.Location = new System.Drawing.Point(493, 13);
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
            this.LblSCalenderYear.Location = new System.Drawing.Point(153, 19);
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
            this.TxtSCalenderYear.Location = new System.Drawing.Point(247, 19);
            this.TxtSCalenderYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSCalenderYear.MaxLength = 50;
            this.TxtSCalenderYear.Name = "TxtSCalenderYear";
            this.TxtSCalenderYear.Size = new System.Drawing.Size(110, 21);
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
            this.LblHelp.Location = new System.Drawing.Point(362, 22);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // FrmNonWorkingSaturday
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(750, 532);
            this.Controls.Add(this.TbCtrlLeaveCalender);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmNonWorkingSaturday";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Working / Non - Working Days";
            this.Activated += new System.EventHandler(this.FrmNonWorkingSaturday_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmNonWorkingSaturday_FormClosing);
            this.Load += new System.EventHandler(this.FrmNonWorkingSaturday_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmNonWorkingSaturday_KeyPress);
            this.TbCtrlLeaveCalender.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCalender)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSCalender)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblDeleteRow;
        private DataGridViewEx GrdCalender;
        private System.Windows.Forms.Label LblCalenderYear;
        private System.Windows.Forms.TextBox TxtCalenderYear;
        private System.Windows.Forms.TabControl TbCtrlLeaveCalender;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TabPage Edit;
        private DataGridViewEx GrdSCalender;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSCalenderYear;
        private System.Windows.Forms.TextBox TxtSCalenderYear;
        private System.Windows.Forms.Label LblHelp;
        private CalendarColumn Date;
        private System.Windows.Forms.DataGridViewTextBoxColumn DayName;
        private System.Windows.Forms.DataGridViewTextBoxColumn Particulars;
        private System.Windows.Forms.DataGridViewComboBoxColumn WorkingLeave;
        private System.Windows.Forms.DataGridViewTextBoxColumn CalenderYear;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtlocationName;
        private System.Windows.Forms.TextBox TxtlocationCode;
    }
}