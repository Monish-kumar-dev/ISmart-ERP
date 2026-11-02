namespace SWOT_MFG
{
    partial class FrmStockStatement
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmStockStatement));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblLocCode = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.LblHp4 = new System.Windows.Forms.Label();
            this.flxGrdRej = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.lblEntryNo = new System.Windows.Forms.Label();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.TxtEntryDate = new System.Windows.Forms.TextBox();
            this.lblEntryDate = new System.Windows.Forms.Label();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.TbStockDetails = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.View = new System.Windows.Forms.TabPage();
            this.BtnGet = new System.Windows.Forms.Button();
            this.GrdOperation = new System.Windows.Forms.DataGridView();
            this.IssueNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ItemName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LocationCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.lblEdit = new System.Windows.Forms.Label();
            this.TxtSLocName = new System.Windows.Forms.TextBox();
            this.TxtSLocCode = new System.Windows.Forms.TextBox();
            this.LblLocation = new System.Windows.Forms.Label();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.TxtSToDate = new System.Windows.Forms.TextBox();
            this.TxtSFromDate = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.LblSGrnNo = new System.Windows.Forms.Label();
            this.TxtSEntryNo = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.flxGrdRej)).BeginInit();
            this.TbStockDetails.SuspendLayout();
            this.Add.SuspendLayout();
            this.View.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOperation)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(634, 491);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 21;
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
            this.BtnSubmit.Location = new System.Drawing.Point(534, 491);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 20;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblLocCode
            // 
            this.LblLocCode.AutoSize = true;
            this.LblLocCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblLocCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocCode.ForeColor = System.Drawing.Color.Black;
            this.LblLocCode.Location = new System.Drawing.Point(124, 12);
            this.LblLocCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocCode.Name = "LblLocCode";
            this.LblLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocCode.Size = new System.Drawing.Size(92, 15);
            this.LblLocCode.TabIndex = 205;
            this.LblLocCode.Text = "Location Code :";
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.Color.White;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocCode.Location = new System.Drawing.Point(219, 9);
            this.TxtLocCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocCode.MaxLength = 100;
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.ReadOnly = true;
            this.TxtLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocCode.Size = new System.Drawing.Size(81, 21);
            this.TxtLocCode.TabIndex = 204;
            this.TxtLocCode.TabStop = false;
            this.TxtLocCode.Tag = "S Location Code";
            this.TxtLocCode.TextChanged += new System.EventHandler(this.TxtLocCode_TextChanged);
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            this.TxtLocCode.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            // 
            // LblHp4
            // 
            this.LblHp4.AutoSize = true;
            this.LblHp4.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp4.ForeColor = System.Drawing.Color.Blue;
            this.LblHp4.Location = new System.Drawing.Point(426, 12);
            this.LblHp4.Name = "LblHp4";
            this.LblHp4.Size = new System.Drawing.Size(105, 15);
            this.LblHp4.TabIndex = 206;
            this.LblHp4.Text = "Press F1 For Help";
            this.LblHp4.Visible = false;
            // 
            // flxGrdRej
            // 
            this.flxGrdRej.AllowAddNew = true;
            this.flxGrdRej.AllowEditing = false;
            this.flxGrdRej.BackColor = System.Drawing.Color.LightSkyBlue;
            this.flxGrdRej.ColumnInfo = resources.GetString("flxGrdRej.ColumnInfo");
            this.flxGrdRej.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.flxGrdRej.Location = new System.Drawing.Point(11, 71);
            this.flxGrdRej.Name = "flxGrdRej";
            this.flxGrdRej.Rows.DefaultSize = 19;
            this.flxGrdRej.Size = new System.Drawing.Size(1204, 409);
            this.flxGrdRej.StyleInfo = resources.GetString("flxGrdRej.StyleInfo");
            this.flxGrdRej.TabIndex = 209;
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.White;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocName.Location = new System.Drawing.Point(299, 9);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.ReadOnly = true;
            this.TxtLocName.Size = new System.Drawing.Size(124, 21);
            this.TxtLocName.TabIndex = 210;
            this.TxtLocName.Tag = "S Item Code";
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(811, 9);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(85, 21);
            this.TxtTo.TabIndex = 441;
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(781, 12);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 440;
            this.LblTo.Text = "To :";
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(670, 9);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(85, 21);
            this.TxtFrom.TabIndex = 439;
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(625, 12);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 438;
            this.LblFrom.Text = "From :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(1012, 9);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(90, 26);
            this.BtnProcess.TabIndex = 13;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // lblEntryNo
            // 
            this.lblEntryNo.AutoSize = true;
            this.lblEntryNo.Location = new System.Drawing.Point(157, 41);
            this.lblEntryNo.Name = "lblEntryNo";
            this.lblEntryNo.Size = new System.Drawing.Size(59, 15);
            this.lblEntryNo.TabIndex = 442;
            this.lblEntryNo.Text = "Entry No :";
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BackColor = System.Drawing.Color.White;
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Location = new System.Drawing.Point(219, 38);
            this.TxtEntryNo.MaxLength = 100;
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(75, 21);
            this.TxtEntryNo.TabIndex = 443;
            // 
            // TxtEntryDate
            // 
            this.TxtEntryDate.BackColor = System.Drawing.Color.White;
            this.TxtEntryDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryDate.Location = new System.Drawing.Point(670, 38);
            this.TxtEntryDate.MaxLength = 10;
            this.TxtEntryDate.Name = "TxtEntryDate";
            this.TxtEntryDate.Size = new System.Drawing.Size(85, 21);
            this.TxtEntryDate.TabIndex = 444;
            this.TxtEntryDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEntryDate_KeyPress);
            // 
            // lblEntryDate
            // 
            this.lblEntryDate.AutoSize = true;
            this.lblEntryDate.Location = new System.Drawing.Point(598, 41);
            this.lblEntryDate.Name = "lblEntryDate";
            this.lblEntryDate.Size = new System.Drawing.Size(69, 15);
            this.lblEntryDate.TabIndex = 445;
            this.lblEntryDate.Text = "Entry Date :";
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.White;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Location = new System.Drawing.Point(293, 38);
            this.TxtAccYear.MaxLength = 100;
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.Size = new System.Drawing.Size(100, 21);
            this.TxtAccYear.TabIndex = 446;
            // 
            // TbStockDetails
            // 
            this.TbStockDetails.Controls.Add(this.Add);
            this.TbStockDetails.Controls.Add(this.View);
            this.TbStockDetails.Location = new System.Drawing.Point(3, 2);
            this.TbStockDetails.Name = "TbStockDetails";
            this.TbStockDetails.SelectedIndex = 0;
            this.TbStockDetails.Size = new System.Drawing.Size(1234, 561);
            this.TbStockDetails.TabIndex = 447;
            this.TbStockDetails.SelectedIndexChanged += new System.EventHandler(this.TbStockDetails_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.BtnRefresh);
            this.Add.Controls.Add(this.LblLocCode);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.lblEntryDate);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.TxtAccYear);
            this.Add.Controls.Add(this.TxtEntryDate);
            this.Add.Controls.Add(this.TxtLocCode);
            this.Add.Controls.Add(this.TxtTo);
            this.Add.Controls.Add(this.LblHp4);
            this.Add.Controls.Add(this.LblTo);
            this.Add.Controls.Add(this.TxtLocName);
            this.Add.Controls.Add(this.TxtFrom);
            this.Add.Controls.Add(this.TxtEntryNo);
            this.Add.Controls.Add(this.LblFrom);
            this.Add.Controls.Add(this.lblEntryNo);
            this.Add.Controls.Add(this.flxGrdRej);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1226, 533);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(1012, 40);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(4);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(90, 27);
            this.BtnRefresh.TabIndex = 447;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // View
            // 
            this.View.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.View.Controls.Add(this.BtnGet);
            this.View.Controls.Add(this.GrdOperation);
            this.View.Controls.Add(this.lblEdit);
            this.View.Controls.Add(this.TxtSLocName);
            this.View.Controls.Add(this.TxtSLocCode);
            this.View.Controls.Add(this.LblLocation);
            this.View.Controls.Add(this.LblSDate);
            this.View.Controls.Add(this.DTP6);
            this.View.Controls.Add(this.DTP5);
            this.View.Controls.Add(this.TxtSToDate);
            this.View.Controls.Add(this.TxtSFromDate);
            this.View.Controls.Add(this.label1);
            this.View.Controls.Add(this.label2);
            this.View.Controls.Add(this.LblSGrnNo);
            this.View.Controls.Add(this.TxtSEntryNo);
            this.View.Controls.Add(this.BtnShowAll);
            this.View.Location = new System.Drawing.Point(4, 24);
            this.View.Name = "View";
            this.View.Padding = new System.Windows.Forms.Padding(3);
            this.View.Size = new System.Drawing.Size(1226, 533);
            this.View.TabIndex = 1;
            this.View.Text = "View";
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(997, 41);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(95, 35);
            this.BtnGet.TabIndex = 435;
            this.BtnGet.Text = "&Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // GrdOperation
            // 
            this.GrdOperation.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdOperation.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdOperation.ColumnHeadersHeight = 40;
            this.GrdOperation.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdOperation.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.IssueNo,
            this.ItemName,
            this.LocationCode,
            this.Column1,
            this.Column2,
            this.dataGridViewImageColumn1});
            this.GrdOperation.GridColor = System.Drawing.Color.Black;
            this.GrdOperation.Location = new System.Drawing.Point(183, 93);
            this.GrdOperation.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.GrdOperation.Name = "GrdOperation";
            this.GrdOperation.RowHeadersWidth = 75;
            this.GrdOperation.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdOperation.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdOperation.Size = new System.Drawing.Size(786, 359);
            this.GrdOperation.TabIndex = 434;
            this.GrdOperation.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdOperation_CellContentClick);
            this.GrdOperation.Sorted += new System.EventHandler(this.GrdOperation_Sorted);
            // 
            // IssueNo
            // 
            this.IssueNo.DataPropertyName = "EntryNo";
            this.IssueNo.HeaderText = "Entry No";
            this.IssueNo.Name = "IssueNo";
            this.IssueNo.ReadOnly = true;
            this.IssueNo.Width = 180;
            // 
            // ItemName
            // 
            this.ItemName.DataPropertyName = "EntryDate";
            this.ItemName.HeaderText = "Entry Date";
            this.ItemName.Name = "ItemName";
            this.ItemName.ReadOnly = true;
            // 
            // LocationCode
            // 
            this.LocationCode.DataPropertyName = "LocationCode";
            this.LocationCode.HeaderText = "Location Code";
            this.LocationCode.Name = "LocationCode";
            this.LocationCode.ReadOnly = true;
            // 
            // Column1
            // 
            this.Column1.DataPropertyName = "FromDt";
            this.Column1.HeaderText = "From Date";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            // 
            // Column2
            // 
            this.Column2.DataPropertyName = "ToDt";
            this.Column2.HeaderText = "To Date";
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "View";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.ReadOnly = true;
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.Width = 80;
            // 
            // lblEdit
            // 
            this.lblEdit.AutoSize = true;
            this.lblEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.lblEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblEdit.ForeColor = System.Drawing.Color.Blue;
            this.lblEdit.Location = new System.Drawing.Point(385, 41);
            this.lblEdit.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblEdit.Name = "lblEdit";
            this.lblEdit.Size = new System.Drawing.Size(105, 15);
            this.lblEdit.TabIndex = 423;
            this.lblEdit.Text = "Press F1 For Help";
            this.lblEdit.Visible = false;
            // 
            // TxtSLocName
            // 
            this.TxtSLocName.AcceptsReturn = true;
            this.TxtSLocName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLocName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSLocName.Location = new System.Drawing.Point(271, 9);
            this.TxtSLocName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtSLocName.MaxLength = 100;
            this.TxtSLocName.Name = "TxtSLocName";
            this.TxtSLocName.ReadOnly = true;
            this.TxtSLocName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSLocName.Size = new System.Drawing.Size(184, 21);
            this.TxtSLocName.TabIndex = 432;
            this.TxtSLocName.Tag = " ";
            // 
            // TxtSLocCode
            // 
            this.TxtSLocCode.BackColor = System.Drawing.Color.White;
            this.TxtSLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLocCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSLocCode.Location = new System.Drawing.Point(198, 9);
            this.TxtSLocCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSLocCode.MaxLength = 100;
            this.TxtSLocCode.Name = "TxtSLocCode";
            this.TxtSLocCode.ReadOnly = true;
            this.TxtSLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSLocCode.Size = new System.Drawing.Size(74, 21);
            this.TxtSLocCode.TabIndex = 431;
            this.TxtSLocCode.TabStop = false;
            this.TxtSLocCode.Tag = " ";
            this.TxtSLocCode.DoubleClick += new System.EventHandler(this.TxtSLocCode_DoubleClick);
            this.TxtSLocCode.Enter += new System.EventHandler(this.TxtSLocCode_Enter);
            this.TxtSLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSLocCode_KeyDown);
            this.TxtSLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSLocCode_KeyPress);
            this.TxtSLocCode.Leave += new System.EventHandler(this.TxtSLocCode_Leave);
            // 
            // LblLocation
            // 
            this.LblLocation.AutoSize = true;
            this.LblLocation.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblLocation.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocation.ForeColor = System.Drawing.Color.Black;
            this.LblLocation.Location = new System.Drawing.Point(135, 12);
            this.LblLocation.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocation.Name = "LblLocation";
            this.LblLocation.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocation.Size = new System.Drawing.Size(60, 15);
            this.LblLocation.TabIndex = 433;
            this.LblLocation.Text = "Location :";
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(661, 10);
            this.LblSDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(77, 15);
            this.LblSDate.TabIndex = 430;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // DTP6
            // 
            this.DTP6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP6.Location = new System.Drawing.Point(900, 9);
            this.DTP6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(19, 21);
            this.DTP6.TabIndex = 429;
            this.DTP6.ValueChanged += new System.EventHandler(this.DTP6_ValueChanged);
            this.DTP6.Validated += new System.EventHandler(this.DTP6_Validated);
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(640, 9);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.MinimumSize = new System.Drawing.Size(4, 21);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 428;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            this.DTP5.Validated += new System.EventHandler(this.DTP5_Validated);
            // 
            // TxtSToDate
            // 
            this.TxtSToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSToDate.Location = new System.Drawing.Point(831, 9);
            this.TxtSToDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtSToDate.Name = "TxtSToDate";
            this.TxtSToDate.Size = new System.Drawing.Size(85, 21);
            this.TxtSToDate.TabIndex = 427;
            this.TxtSToDate.Enter += new System.EventHandler(this.TxtSToDate_Enter);
            this.TxtSToDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSToDate_KeyPress);
            this.TxtSToDate.Leave += new System.EventHandler(this.TxtSToDate_Leave);
            // 
            // TxtSFromDate
            // 
            this.TxtSFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSFromDate.Location = new System.Drawing.Point(569, 9);
            this.TxtSFromDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtSFromDate.Name = "TxtSFromDate";
            this.TxtSFromDate.Size = new System.Drawing.Size(85, 21);
            this.TxtSFromDate.TabIndex = 426;
            this.TxtSFromDate.Enter += new System.EventHandler(this.TxtSFromDate_Enter);
            this.TxtSFromDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSFromDate_KeyPress);
            this.TxtSFromDate.Leave += new System.EventHandler(this.TxtSFromDate_Leave);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(802, 11);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(27, 15);
            this.label1.TabIndex = 425;
            this.label1.Text = "To :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(523, 11);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(42, 15);
            this.label2.TabIndex = 424;
            this.label2.Text = "From :";
            // 
            // LblSGrnNo
            // 
            this.LblSGrnNo.AutoSize = true;
            this.LblSGrnNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSGrnNo.Location = new System.Drawing.Point(136, 41);
            this.LblSGrnNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSGrnNo.Name = "LblSGrnNo";
            this.LblSGrnNo.Size = new System.Drawing.Size(59, 15);
            this.LblSGrnNo.TabIndex = 422;
            this.LblSGrnNo.Text = "Entry No :";
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSEntryNo.Location = new System.Drawing.Point(198, 38);
            this.TxtSEntryNo.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.TxtSEntryNo.Name = "TxtSEntryNo";
            this.TxtSEntryNo.Size = new System.Drawing.Size(184, 21);
            this.TxtSEntryNo.TabIndex = 420;
            this.TxtSEntryNo.Tag = "";
            this.TxtSEntryNo.DoubleClick += new System.EventHandler(this.TxtSEntryNo_DoubleClick);
            this.TxtSEntryNo.Enter += new System.EventHandler(this.TxtSEntryNo_Enter);
            this.TxtSEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEntryNo_KeyDown);
            this.TxtSEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEntryNo_KeyPress);
            this.TxtSEntryNo.Leave += new System.EventHandler(this.TxtSEntryNo_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(997, 7);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(95, 34);
            this.BtnShowAll.TabIndex = 421;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.DataPropertyName = "EntryNo";
            this.dataGridViewTextBoxColumn1.HeaderText = "JobCard No";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 130;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.DataPropertyName = "EntryDate";
            this.dataGridViewTextBoxColumn2.HeaderText = "JobCard Date";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 270;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.DataPropertyName = "LocationCode";
            this.dataGridViewTextBoxColumn3.HeaderText = "GRN No";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            this.dataGridViewTextBoxColumn3.Width = 200;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.DataPropertyName = "FromDate";
            this.dataGridViewTextBoxColumn4.HeaderText = "Supplier Code";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            this.dataGridViewTextBoxColumn4.Width = 150;
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.DataPropertyName = "ToDate";
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            this.dataGridViewTextBoxColumn5.DefaultCellStyle = dataGridViewCellStyle2;
            this.dataGridViewTextBoxColumn5.HeaderText = "Supplier Name";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.ReadOnly = true;
            this.dataGridViewTextBoxColumn5.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn5.Width = 200;
            // 
            // dataGridViewTextBoxColumn6
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F0";
            this.dataGridViewTextBoxColumn6.DefaultCellStyle = dataGridViewCellStyle3;
            this.dataGridViewTextBoxColumn6.HeaderText = "Item Code";
            this.dataGridViewTextBoxColumn6.Name = "dataGridViewTextBoxColumn6";
            this.dataGridViewTextBoxColumn6.ReadOnly = true;
            this.dataGridViewTextBoxColumn6.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn6.Width = 150;
            // 
            // dataGridViewTextBoxColumn7
            // 
            this.dataGridViewTextBoxColumn7.HeaderText = "Item Name";
            this.dataGridViewTextBoxColumn7.Name = "dataGridViewTextBoxColumn7";
            this.dataGridViewTextBoxColumn7.ReadOnly = true;
            this.dataGridViewTextBoxColumn7.Width = 200;
            // 
            // dataGridViewTextBoxColumn8
            // 
            this.dataGridViewTextBoxColumn8.HeaderText = "Reson";
            this.dataGridViewTextBoxColumn8.Name = "dataGridViewTextBoxColumn8";
            this.dataGridViewTextBoxColumn8.Width = 200;
            // 
            // FrmStockStatement
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.ClientSize = new System.Drawing.Size(1237, 563);
            this.Controls.Add(this.TbStockDetails);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.Black;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmStockStatement";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Stock Statement";
            this.Activated += new System.EventHandler(this.FrmStockStatement_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmStockStatement_FormClosing);
            this.Load += new System.EventHandler(this.FrmStockStatement_Load);
            ((System.ComponentModel.ISupportInitialize)(this.flxGrdRej)).EndInit();
            this.TbStockDetails.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.View.ResumeLayout(false);
            this.View.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOperation)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn7;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn8;
        public System.Windows.Forms.Label LblLocCode;
        public System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Label LblHp4;
        private C1.Win.C1FlexGrid.C1FlexGrid flxGrdRej;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label lblEntryNo;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.TextBox TxtEntryDate;
        private System.Windows.Forms.Label lblEntryDate;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.TabControl TbStockDetails;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage View;
        private System.Windows.Forms.DataGridView GrdOperation;
        private System.Windows.Forms.Label lblEdit;
        public System.Windows.Forms.TextBox TxtSLocName;
        public System.Windows.Forms.TextBox TxtSLocCode;
        public System.Windows.Forms.Label LblLocation;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.DateTimePicker DTP6;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox TxtSToDate;
        private System.Windows.Forms.TextBox TxtSFromDate;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label LblSGrnNo;
        private System.Windows.Forms.TextBox TxtSEntryNo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.DataGridViewTextBoxColumn IssueNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn ItemName;
        private System.Windows.Forms.DataGridViewTextBoxColumn LocationCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
    }
}