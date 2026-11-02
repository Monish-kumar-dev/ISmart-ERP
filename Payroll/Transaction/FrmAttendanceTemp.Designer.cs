namespace SWOT_MFG
{
    partial class FrmAttendanceTemp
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmAttendanceTemp));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TbCtrlAttendance = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblDate = new System.Windows.Forms.Label();
            this.dpkAttendanceDate = new System.Windows.Forms.DateTimePicker();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblAttendanceDate = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblS1 = new System.Windows.Forms.Label();
            this.gvAttendance = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewButtonColumn1 = new System.Windows.Forms.DataGridViewButtonColumn();
            this.Flag = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.WorkedHalfTime = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Less8HrsWorked = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrpDetails = new System.Windows.Forms.GroupBox();
            this.label2 = new System.Windows.Forms.Label();
            this.pictureBox1 = new System.Windows.Forms.PictureBox();
            this.label1 = new System.Windows.Forms.Label();
            this.gvDetials = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewTextBoxColumn15 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn16 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn17 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TxtDate = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblSDate = new System.Windows.Forms.Label();
            this.SearchDPT = new System.Windows.Forms.DateTimePicker();
            this.GrdSAttendance = new SWOT_MFG.DataGridViewEx();
            this.Date = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSAttendanceDate = new System.Windows.Forms.Label();
            this.TxtSDate = new System.Windows.Forms.TextBox();
            this.Details = new System.Windows.Forms.DataGridViewButtonColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.LateCount = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LateMinutes = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DesignationCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DesignationName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TbCtrlAttendance.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.gvAttendance)).BeginInit();
            this.GrpDetails.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.gvDetials)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSAttendance)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlAttendance
            // 
            this.TbCtrlAttendance.Controls.Add(this.Add);
            this.TbCtrlAttendance.Controls.Add(this.Edit);
            this.TbCtrlAttendance.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlAttendance.Location = new System.Drawing.Point(1, 2);
            this.TbCtrlAttendance.Margin = new System.Windows.Forms.Padding(4);
            this.TbCtrlAttendance.Name = "TbCtrlAttendance";
            this.TbCtrlAttendance.SelectedIndex = 0;
            this.TbCtrlAttendance.Size = new System.Drawing.Size(1077, 616);
            this.TbCtrlAttendance.TabIndex = 1;
            this.TbCtrlAttendance.SelectedIndexChanged += new System.EventHandler(this.TbCtrlDesination_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Add.Controls.Add(this.LblDate);
            this.Add.Controls.Add(this.dpkAttendanceDate);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.LblAttendanceDate);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.gvAttendance);
            this.Add.Controls.Add(this.GrpDetails);
            this.Add.Controls.Add(this.TxtDate);
            this.Add.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 27);
            this.Add.Margin = new System.Windows.Forms.Padding(4);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(4);
            this.Add.Size = new System.Drawing.Size(1069, 585);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(269, 26);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(98, 18);
            this.LblDate.TabIndex = 37;
            this.LblDate.Text = "(dd/MM/yyyy)";
            this.LblDate.Visible = false;
            // 
            // dpkAttendanceDate
            // 
            this.dpkAttendanceDate.CustomFormat = "dd/MMM/yyyy";
            this.dpkAttendanceDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dpkAttendanceDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dpkAttendanceDate.Location = new System.Drawing.Point(219, 22);
            this.dpkAttendanceDate.Margin = new System.Windows.Forms.Padding(4);
            this.dpkAttendanceDate.Name = "dpkAttendanceDate";
            this.dpkAttendanceDate.Size = new System.Drawing.Size(22, 26);
            this.dpkAttendanceDate.TabIndex = 10;
            this.dpkAttendanceDate.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            this.dpkAttendanceDate.Validated += new System.EventHandler(this.dpkAttendanceDate_Validated);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(936, 563);
            this.LblMandatory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(125, 18);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // LblAttendanceDate
            // 
            this.LblAttendanceDate.AutoSize = true;
            this.LblAttendanceDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAttendanceDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblAttendanceDate.Location = new System.Drawing.Point(94, 26);
            this.LblAttendanceDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblAttendanceDate.Name = "LblAttendanceDate";
            this.LblAttendanceDate.Size = new System.Drawing.Size(44, 18);
            this.LblAttendanceDate.TabIndex = 4;
            this.LblAttendanceDate.Text = "Date :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(484, 544);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 6;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(484, 544);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 5;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Visible = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(247, 26);
            this.LblS1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // gvAttendance
            // 
            this.gvAttendance.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.gvAttendance.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.gvAttendance.ColumnHeadersHeight = 40;
            this.gvAttendance.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.gvAttendance.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn1,
            this.dataGridViewTextBoxColumn2,
            this.dataGridViewTextBoxColumn3,
            this.dataGridViewTextBoxColumn4,
            this.dataGridViewTextBoxColumn5,
            this.dataGridViewTextBoxColumn6,
            this.dataGridViewTextBoxColumn7,
            this.dataGridViewButtonColumn1,
            this.Flag,
            this.Column4,
            this.WorkedHalfTime,
            this.Less8HrsWorked});
            this.gvAttendance.GridColor = System.Drawing.Color.Black;
            this.gvAttendance.Location = new System.Drawing.Point(8, 71);
            this.gvAttendance.Margin = new System.Windows.Forms.Padding(4);
            this.gvAttendance.Name = "gvAttendance";
            this.gvAttendance.RowHeadersWidth = 70;
            this.gvAttendance.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.gvAttendance.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.CellSelect;
            this.gvAttendance.Size = new System.Drawing.Size(1052, 461);
            this.gvAttendance.TabIndex = 9;
            this.gvAttendance.Tag = "SSOOOOOO";
            this.gvAttendance.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.gvAttendance_CellContentClick);
            this.gvAttendance.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.gvAttendance_CellEnter);
            this.gvAttendance.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.gvAttendance_CellLeave);
            this.gvAttendance.CellValidated += new System.Windows.Forms.DataGridViewCellEventHandler(this.gvAttendance_CellValidated);
            this.gvAttendance.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.gvAttendance_RowsAdded);
            this.gvAttendance.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.gvAttendance_RowsRemoved);
            this.gvAttendance.Validated += new System.EventHandler(this.gvAttendance_Validated);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Employee Code";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Employee Name";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 200;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "In Time";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            this.dataGridViewTextBoxColumn3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn3.Width = 75;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Out Time";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            this.dataGridViewTextBoxColumn4.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn4.Width = 75;
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.HeaderText = "Working Hours";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.ReadOnly = true;
            this.dataGridViewTextBoxColumn5.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn5.Width = 75;
            // 
            // dataGridViewTextBoxColumn6
            // 
            this.dataGridViewTextBoxColumn6.HeaderText = "Late Count";
            this.dataGridViewTextBoxColumn6.Name = "dataGridViewTextBoxColumn6";
            this.dataGridViewTextBoxColumn6.ReadOnly = true;
            this.dataGridViewTextBoxColumn6.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn6.Width = 50;
            // 
            // dataGridViewTextBoxColumn7
            // 
            this.dataGridViewTextBoxColumn7.HeaderText = "Late Minutes";
            this.dataGridViewTextBoxColumn7.Name = "dataGridViewTextBoxColumn7";
            this.dataGridViewTextBoxColumn7.ReadOnly = true;
            this.dataGridViewTextBoxColumn7.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn7.Width = 75;
            // 
            // dataGridViewButtonColumn1
            // 
            this.dataGridViewButtonColumn1.HeaderText = "Details";
            this.dataGridViewButtonColumn1.Name = "dataGridViewButtonColumn1";
            this.dataGridViewButtonColumn1.Text = "Details";
            this.dataGridViewButtonColumn1.ToolTipText = "View Details";
            this.dataGridViewButtonColumn1.UseColumnTextForButtonValue = true;
            this.dataGridViewButtonColumn1.Width = 75;
            // 
            // Flag
            // 
            this.Flag.HeaderText = "Flag";
            this.Flag.Name = "Flag";
            this.Flag.ReadOnly = true;
            this.Flag.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Flag.Visible = false;
            // 
            // Column4
            // 
            this.Column4.HeaderText = "Absent / Present";
            this.Column4.Name = "Column4";
            this.Column4.ReadOnly = true;
            this.Column4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // WorkedHalfTime
            // 
            this.WorkedHalfTime.HeaderText = "Worked Half Time";
            this.WorkedHalfTime.Name = "WorkedHalfTime";
            this.WorkedHalfTime.ReadOnly = true;
            this.WorkedHalfTime.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Less8HrsWorked
            // 
            this.Less8HrsWorked.HeaderText = "<8Hrs. Worked";
            this.Less8HrsWorked.Name = "Less8HrsWorked";
            this.Less8HrsWorked.ReadOnly = true;
            this.Less8HrsWorked.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Less8HrsWorked.Width = 75;
            // 
            // GrpDetails
            // 
            this.GrpDetails.BackColor = System.Drawing.Color.Transparent;
            this.GrpDetails.Controls.Add(this.label2);
            this.GrpDetails.Controls.Add(this.pictureBox1);
            this.GrpDetails.Controls.Add(this.label1);
            this.GrpDetails.Controls.Add(this.gvDetials);
            this.GrpDetails.Location = new System.Drawing.Point(219, 71);
            this.GrpDetails.Margin = new System.Windows.Forms.Padding(4);
            this.GrpDetails.Name = "GrpDetails";
            this.GrpDetails.Padding = new System.Windows.Forms.Padding(4);
            this.GrpDetails.Size = new System.Drawing.Size(473, 461);
            this.GrpDetails.TabIndex = 2;
            this.GrpDetails.TabStop = false;
            this.GrpDetails.Visible = false;
            // 
            // label2
            // 
            this.label2.BackColor = System.Drawing.Color.DarkRed;
            this.label2.Location = new System.Drawing.Point(-4, 42);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(477, 4);
            this.label2.TabIndex = 13;
            this.label2.Text = "label2";
            // 
            // pictureBox1
            // 
            this.pictureBox1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("pictureBox1.BackgroundImage")));
            this.pictureBox1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.pictureBox1.Cursor = System.Windows.Forms.Cursors.Hand;
            this.pictureBox1.Location = new System.Drawing.Point(440, 11);
            this.pictureBox1.Margin = new System.Windows.Forms.Padding(4);
            this.pictureBox1.Name = "pictureBox1";
            this.pictureBox1.Size = new System.Drawing.Size(27, 28);
            this.pictureBox1.TabIndex = 12;
            this.pictureBox1.TabStop = false;
            this.pictureBox1.Click += new System.EventHandler(this.pictureBox1_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(8, 17);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(81, 13);
            this.label1.TabIndex = 11;
            this.label1.Text = "Login Details";
            // 
            // gvDetials
            // 
            this.gvDetials.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill;
            this.gvDetials.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.gvDetials.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.gvDetials.ColumnHeadersHeight = 40;
            this.gvDetials.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.gvDetials.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn15,
            this.dataGridViewTextBoxColumn16,
            this.dataGridViewTextBoxColumn17});
            this.gvDetials.EditMode = System.Windows.Forms.DataGridViewEditMode.EditProgrammatically;
            this.gvDetials.GridColor = System.Drawing.Color.Black;
            this.gvDetials.Location = new System.Drawing.Point(8, 58);
            this.gvDetials.Margin = new System.Windows.Forms.Padding(4);
            this.gvDetials.Name = "gvDetials";
            this.gvDetials.RowHeadersWidth = 70;
            this.gvDetials.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.gvDetials.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.gvDetials.Size = new System.Drawing.Size(456, 394);
            this.gvDetials.TabIndex = 10;
            this.gvDetials.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.gvDetials_RowsAdded);
            this.gvDetials.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.gvDetials_RowsRemoved);
            // 
            // dataGridViewTextBoxColumn15
            // 
            this.dataGridViewTextBoxColumn15.HeaderText = "In Time";
            this.dataGridViewTextBoxColumn15.Name = "dataGridViewTextBoxColumn15";
            this.dataGridViewTextBoxColumn15.ReadOnly = true;
            this.dataGridViewTextBoxColumn15.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // dataGridViewTextBoxColumn16
            // 
            this.dataGridViewTextBoxColumn16.HeaderText = "Out Time";
            this.dataGridViewTextBoxColumn16.Name = "dataGridViewTextBoxColumn16";
            this.dataGridViewTextBoxColumn16.ReadOnly = true;
            this.dataGridViewTextBoxColumn16.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn16.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // dataGridViewTextBoxColumn17
            // 
            this.dataGridViewTextBoxColumn17.HeaderText = "Working Hours";
            this.dataGridViewTextBoxColumn17.Name = "dataGridViewTextBoxColumn17";
            this.dataGridViewTextBoxColumn17.ReadOnly = true;
            this.dataGridViewTextBoxColumn17.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // TxtDate
            // 
            this.TxtDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDate.Location = new System.Drawing.Point(142, 22);
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(100, 26);
            this.TxtDate.TabIndex = 11;
            this.TxtDate.TextChanged += new System.EventHandler(this.TxtDate_TextChanged);
            this.TxtDate.Enter += new System.EventHandler(this.TxtDate_Enter);
            this.TxtDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDate_KeyPress);
            this.TxtDate.Leave += new System.EventHandler(this.TxtDate_Leave);
            this.TxtDate.Validated += new System.EventHandler(this.TxtDate_Validated);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Edit.Controls.Add(this.LblSDate);
            this.Edit.Controls.Add(this.SearchDPT);
            this.Edit.Controls.Add(this.GrdSAttendance);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.LblSAttendanceDate);
            this.Edit.Controls.Add(this.TxtSDate);
            this.Edit.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 27);
            this.Edit.Margin = new System.Windows.Forms.Padding(4);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(4);
            this.Edit.Size = new System.Drawing.Size(1069, 585);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(424, 30);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(98, 18);
            this.LblSDate.TabIndex = 38;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // SearchDPT
            // 
            this.SearchDPT.CustomFormat = "dd/MMM/yyyy";
            this.SearchDPT.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.SearchDPT.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.SearchDPT.Location = new System.Drawing.Point(393, 27);
            this.SearchDPT.Margin = new System.Windows.Forms.Padding(4);
            this.SearchDPT.Name = "SearchDPT";
            this.SearchDPT.Size = new System.Drawing.Size(21, 26);
            this.SearchDPT.TabIndex = 11;
            this.SearchDPT.ValueChanged += new System.EventHandler(this.SearchDPT_ValueChanged);
            this.SearchDPT.Validated += new System.EventHandler(this.SearchDPT_Validated);
            // 
            // GrdSAttendance
            // 
            this.GrdSAttendance.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle3.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle3.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle3.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle3.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSAttendance.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle3;
            this.GrdSAttendance.ColumnHeadersHeight = 40;
            this.GrdSAttendance.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSAttendance.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Date,
            this.dataGridViewImageColumn1,
            this.dataGridViewImageColumn2});
            this.GrdSAttendance.GridColor = System.Drawing.Color.Black;
            this.GrdSAttendance.Location = new System.Drawing.Point(268, 71);
            this.GrdSAttendance.Margin = new System.Windows.Forms.Padding(4);
            this.GrdSAttendance.Name = "GrdSAttendance";
            this.GrdSAttendance.RowHeadersWidth = 70;
            this.GrdSAttendance.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSAttendance.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSAttendance.Size = new System.Drawing.Size(533, 504);
            this.GrdSAttendance.TabIndex = 4;
            this.GrdSAttendance.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSAttendance_CellContentClick);
            this.GrdSAttendance.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSAttendance_CellLeave);
            this.GrdSAttendance.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSAttendance_RowsAdded);
            this.GrdSAttendance.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSAttendance_RowsRemoved);
            // 
            // Date
            // 
            this.Date.HeaderText = "Date";
            this.Date.Name = "Date";
            this.Date.ReadOnly = true;
            this.Date.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Date.Width = 250;
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.ToolTipText = "Edit";
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.ToolTipText = "Delete";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(701, 22);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSAttendanceDate
            // 
            this.LblSAttendanceDate.AutoSize = true;
            this.LblSAttendanceDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSAttendanceDate.Location = new System.Drawing.Point(267, 30);
            this.LblSAttendanceDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSAttendanceDate.Name = "LblSAttendanceDate";
            this.LblSAttendanceDate.Size = new System.Drawing.Size(44, 18);
            this.LblSAttendanceDate.TabIndex = 3;
            this.LblSAttendanceDate.Text = "Date :";
            // 
            // TxtSDate
            // 
            this.TxtSDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSDate.Location = new System.Drawing.Point(315, 27);
            this.TxtSDate.Name = "TxtSDate";
            this.TxtSDate.Size = new System.Drawing.Size(100, 26);
            this.TxtSDate.TabIndex = 12;
            this.TxtSDate.TextChanged += new System.EventHandler(this.TxtSDate_TextChanged);
            this.TxtSDate.Enter += new System.EventHandler(this.TxtSDate_Enter);
            this.TxtSDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSDate_KeyPress);
            this.TxtSDate.Leave += new System.EventHandler(this.TxtSDate_Leave);
            this.TxtSDate.Validated += new System.EventHandler(this.TxtSDate_Validated);
            // 
            // Details
            // 
            this.Details.HeaderText = "Details";
            this.Details.Name = "Details";
            this.Details.Text = "Details";
            this.Details.UseColumnTextForButtonValue = true;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEdit.ToolTipText = "Edit";
            this.GrdEdit.Width = 50;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDelete.ToolTipText = "Delete";
            this.GrdDelete.Width = 50;
            // 
            // LateCount
            // 
            this.LateCount.HeaderText = "Late Count";
            this.LateCount.Name = "LateCount";
            // 
            // LateMinutes
            // 
            this.LateMinutes.HeaderText = "Late Minutes";
            this.LateMinutes.Name = "LateMinutes";
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Category";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column1.Visible = false;
            this.Column1.Width = 130;
            // 
            // DesignationCode
            // 
            this.DesignationCode.HeaderText = "Element Code";
            this.DesignationCode.Name = "DesignationCode";
            this.DesignationCode.ReadOnly = true;
            this.DesignationCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DesignationCode.Width = 130;
            // 
            // DesignationName
            // 
            this.DesignationName.HeaderText = "Description";
            this.DesignationName.Name = "DesignationName";
            this.DesignationName.ReadOnly = true;
            this.DesignationName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DesignationName.Width = 200;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Category";
            this.Column2.Name = "Column2";
            this.Column2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column2.Width = 125;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "ShortName";
            this.Column3.Name = "Column3";
            this.Column3.Visible = false;
            this.Column3.Width = 120;
            // 
            // FrmAttendanceTemp
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1074, 615);
            this.Controls.Add(this.TbCtrlAttendance);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmAttendanceTemp";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Attendance";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmAttendanceTemp_FormClosing);
            this.Load += new System.EventHandler(this.FrmAttendanceTemp_Load);
            this.TbCtrlAttendance.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.gvAttendance)).EndInit();
            this.GrpDetails.ResumeLayout(false);
            this.GrpDetails.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.gvDetials)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSAttendance)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlAttendance;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label LblAttendanceDate;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TabPage Edit;
        private DataGridViewEx GrdSAttendance;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationName;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column3;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSAttendanceDate;
        private System.Windows.Forms.DateTimePicker dpkAttendanceDate;
        private DataGridViewEx gvAttendance;
        private System.Windows.Forms.DataGridViewTextBoxColumn LateCount;
        private System.Windows.Forms.DataGridViewTextBoxColumn LateMinutes;
        private System.Windows.Forms.DataGridViewButtonColumn Details;
        private System.Windows.Forms.GroupBox GrpDetails;
        private System.Windows.Forms.PictureBox pictureBox1;
        private System.Windows.Forms.Label label1;
        private DataGridViewEx gvDetials;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn15;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn16;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn17;
        private System.Windows.Forms.DateTimePicker SearchDPT;
        private System.Windows.Forms.TextBox TxtDate;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.TextBox TxtSDate;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn Date;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn7;
        private System.Windows.Forms.DataGridViewButtonColumn dataGridViewButtonColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Flag;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewTextBoxColumn WorkedHalfTime;
        private System.Windows.Forms.DataGridViewTextBoxColumn Less8HrsWorked;
    }
}