namespace SWOT_MFG
{
    partial class FrmMeterReadingRateUpdate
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
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMeterReadingRateUpdate));
            this.LblMandatory = new System.Windows.Forms.Label();
            this.FrdMeterReadingRate = new System.Windows.Forms.DataGridView();
            this.dataGridViewTextBoxColumn9 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn10 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Rate = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.LblSTariffNo = new System.Windows.Forms.Label();
            this.TxtSTriffNo = new System.Windows.Forms.TextBox();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtRate = new System.Windows.Forms.TextBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.lblhelp = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.FrdMeterReadingRate)).BeginInit();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            this.SuspendLayout();
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(398, 99);
            this.LblMandatory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(110, 15);
            this.LblMandatory.TabIndex = 11;
            this.LblMandatory.Text = "*Mandatory Fields";
            // 
            // FrdMeterReadingRate
            // 
            this.FrdMeterReadingRate.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle3.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle3.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle3.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle3.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.FrdMeterReadingRate.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle3;
            this.FrdMeterReadingRate.ColumnHeadersHeight = 40;
            this.FrdMeterReadingRate.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.FrdMeterReadingRate.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn9,
            this.dataGridViewTextBoxColumn10,
            this.Rate,
            this.dataGridViewImageColumn1,
            this.dataGridViewImageColumn2});
            this.FrdMeterReadingRate.GridColor = System.Drawing.Color.Black;
            this.FrdMeterReadingRate.Location = new System.Drawing.Point(6, 52);
            this.FrdMeterReadingRate.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.FrdMeterReadingRate.Name = "FrdMeterReadingRate";
            this.FrdMeterReadingRate.RowHeadersWidth = 70;
            this.FrdMeterReadingRate.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.FrdMeterReadingRate.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.FrdMeterReadingRate.Size = new System.Drawing.Size(683, 231);
            this.FrdMeterReadingRate.TabIndex = 16;
            this.FrdMeterReadingRate.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTariff_CellContentClick);
            this.FrdMeterReadingRate.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdTariff_RowsAdded);
            this.FrdMeterReadingRate.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdTariff_RowsRemoved);
            // 
            // dataGridViewTextBoxColumn9
            // 
            this.dataGridViewTextBoxColumn9.HeaderText = "From Date";
            this.dataGridViewTextBoxColumn9.Name = "dataGridViewTextBoxColumn9";
            this.dataGridViewTextBoxColumn9.ReadOnly = true;
            this.dataGridViewTextBoxColumn9.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn9.Width = 150;
            // 
            // dataGridViewTextBoxColumn10
            // 
            this.dataGridViewTextBoxColumn10.HeaderText = "To Date";
            this.dataGridViewTextBoxColumn10.Name = "dataGridViewTextBoxColumn10";
            this.dataGridViewTextBoxColumn10.ReadOnly = true;
            this.dataGridViewTextBoxColumn10.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn10.Width = 200;
            // 
            // Rate
            // 
            this.Rate.DecimalLength = 2;
            dataGridViewCellStyle4.Format = "F2";
            this.Rate.DefaultCellStyle = dataGridViewCellStyle4;
            this.Rate.HeaderText = "Rate";
            this.Rate.Name = "Rate";
            this.Rate.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.Width = 80;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.Width = 80;
            // 
            // LblSTariffNo
            // 
            this.LblSTariffNo.AutoSize = true;
            this.LblSTariffNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblSTariffNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblSTariffNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSTariffNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSTariffNo.Location = new System.Drawing.Point(137, 24);
            this.LblSTariffNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSTariffNo.Name = "LblSTariffNo";
            this.LblSTariffNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblSTariffNo.Size = new System.Drawing.Size(66, 15);
            this.LblSTariffNo.TabIndex = 20;
            this.LblSTariffNo.Text = "FromDate :";
            // 
            // TxtSTriffNo
            // 
            this.TxtSTriffNo.AcceptsReturn = true;
            this.TxtSTriffNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSTriffNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSTriffNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSTriffNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSTriffNo.ForeColor = System.Drawing.Color.Black;
            this.TxtSTriffNo.Location = new System.Drawing.Point(219, 20);
            this.TxtSTriffNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtSTriffNo.MaxLength = 50;
            this.TxtSTriffNo.Name = "TxtSTriffNo";
            this.TxtSTriffNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSTriffNo.Size = new System.Drawing.Size(110, 23);
            this.TxtSTriffNo.TabIndex = 21;
            this.TxtSTriffNo.Tag = "";
            this.TxtSTriffNo.TextChanged += new System.EventHandler(this.TxtSTriffNo_TextChanged);
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.DTP2);
            this.GrpAdd.Controls.Add(this.TxtToDate);
            this.GrpAdd.Controls.Add(this.DTP1);
            this.GrpAdd.Controls.Add(this.TxtFromDate);
            this.GrpAdd.Controls.Add(this.label4);
            this.GrpAdd.Controls.Add(this.TxtRate);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(4, 5);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(690, 127);
            this.GrpAdd.TabIndex = 23;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(308, 25);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(53, 15);
            this.label2.TabIndex = 6754;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(29, 25);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(86, 15);
            this.label1.TabIndex = 6753;
            this.label1.Text = "Effective Date :";
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(475, 22);
            this.DTP2.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 21);
            this.DTP2.TabIndex = 6752;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // TxtToDate
            // 
            this.TxtToDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(368, 22);
            this.TxtToDate.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(109, 21);
            this.TxtToDate.TabIndex = 6751;
            this.TxtToDate.Tag = "";
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(230, 22);
            this.DTP1.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 6750;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDate.Location = new System.Drawing.Point(123, 22);
            this.TxtFromDate.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.Size = new System.Drawing.Size(109, 21);
            this.TxtFromDate.TabIndex = 6749;
            this.TxtFromDate.Tag = "";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label4.Cursor = System.Windows.Forms.Cursors.Default;
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Black;
            this.label4.Location = new System.Drawing.Point(78, 52);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label4.Size = new System.Drawing.Size(37, 15);
            this.label4.TabIndex = 23;
            this.label4.Text = "Rate :";
            // 
            // TxtRate
            // 
            this.TxtRate.AcceptsReturn = true;
            this.TxtRate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtRate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtRate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRate.ForeColor = System.Drawing.Color.Black;
            this.TxtRate.Location = new System.Drawing.Point(123, 50);
            this.TxtRate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtRate.MaxLength = 100;
            this.TxtRate.Name = "TxtRate";
            this.TxtRate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtRate.Size = new System.Drawing.Size(102, 23);
            this.TxtRate.TabIndex = 22;
            this.TxtRate.Tag = "";
            this.TxtRate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtRate_KeyPress);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(300, 91);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(90, 32);
            this.BtnCancel.TabIndex = 18;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(210, 91);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(90, 32);
            this.BtnSubmit.TabIndex = 17;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.TxtSTriffNo);
            this.GrpEdit.Controls.Add(this.LblSTariffNo);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.FrdMeterReadingRate);
            this.GrpEdit.Controls.Add(this.lblhelp);
            this.GrpEdit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(4, 128);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(696, 292);
            this.GrpEdit.TabIndex = 24;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(469, 15);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(90, 32);
            this.BtnShowAll.TabIndex = 19;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Tariff No";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Tariff Description";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 200;
            // 
            // lblhelp
            // 
            this.lblhelp.AutoSize = true;
            this.lblhelp.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp.Location = new System.Drawing.Point(335, 24);
            this.lblhelp.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblhelp.Name = "lblhelp";
            this.lblhelp.Size = new System.Drawing.Size(102, 15);
            this.lblhelp.TabIndex = 9;
            this.lblhelp.Text = "Press F1 For Help";
            this.lblhelp.Visible = false;
            // 
            // FrmMeterReadingRateUpdate
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(702, 422);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMeterReadingRateUpdate";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Tag = "Meter Reading Rate Change";
            this.Text = "Meter Reading Rate Change";
            this.Activated += new System.EventHandler(this.FrmTariff_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmTariff_FormClosing);
            this.Load += new System.EventHandler(this.FrmTariff_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FrdMeterReadingRate)).EndInit();
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.DataGridView FrdMeterReadingRate;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        public System.Windows.Forms.Label LblSTariffNo;
        public System.Windows.Forms.TextBox TxtSTriffNo;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        public System.Windows.Forms.Label label4;
        public System.Windows.Forms.TextBox TxtRate;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtFromDate;
        public System.Windows.Forms.Label label2;
        public System.Windows.Forms.Label label1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn9;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn10;
        private TNumEditDataGridViewColumn Rate;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.Label lblhelp;

    }
}