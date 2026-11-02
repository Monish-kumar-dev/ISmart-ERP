namespace SWOT_MFG
{
    partial class frmPartyExpensesUpload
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
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(frmPartyExpensesUpload));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle8 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle9 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TbctrlCus = new System.Windows.Forms.TabControl();
            this.ADD = new System.Windows.Forms.TabPage();
            this.gridUpload = new SWOT_MFG.DataGridViewEx();
            this.label2 = new System.Windows.Forms.Label();
            this.txtfileuploadDt = new System.Windows.Forms.TextBox();
            this.BtnDtdownload = new System.Windows.Forms.Button();
            this.BtnDtupload = new System.Windows.Forms.Button();
            this.BtnDtBrowse = new System.Windows.Forms.Button();
            this.button5 = new System.Windows.Forms.Button();
            this.CmpMonth = new System.Windows.Forms.ComboBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.Txtsearch = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.Btnshowall = new System.Windows.Forms.Button();
            this.GrdEditParty = new SWOT_MFG.DataGridViewEx();
            this.Sno = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();
            this.TbctrlCus.SuspendLayout();
            this.ADD.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.gridUpload)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditParty)).BeginInit();
            this.SuspendLayout();
            // 
            // TbctrlCus
            // 
            this.TbctrlCus.Controls.Add(this.ADD);
            this.TbctrlCus.Controls.Add(this.Edit);
            this.TbctrlCus.Location = new System.Drawing.Point(3, 2);
            this.TbctrlCus.Name = "TbctrlCus";
            this.TbctrlCus.SelectedIndex = 0;
            this.TbctrlCus.Size = new System.Drawing.Size(760, 391);
            this.TbctrlCus.TabIndex = 0;
            this.TbctrlCus.SelectedIndexChanged += new System.EventHandler(this.TbctrlCus_SelectedIndexChanged);
            // 
            // ADD
            // 
            this.ADD.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ADD.Controls.Add(this.gridUpload);
            this.ADD.Controls.Add(this.label2);
            this.ADD.Controls.Add(this.txtfileuploadDt);
            this.ADD.Controls.Add(this.BtnDtdownload);
            this.ADD.Controls.Add(this.BtnDtupload);
            this.ADD.Controls.Add(this.BtnDtBrowse);
            this.ADD.Controls.Add(this.button5);
            this.ADD.Controls.Add(this.CmpMonth);
            this.ADD.Controls.Add(this.label4);
            this.ADD.Controls.Add(this.TxtYear);
            this.ADD.Controls.Add(this.label1);
            this.ADD.Location = new System.Drawing.Point(4, 24);
            this.ADD.Name = "ADD";
            this.ADD.Padding = new System.Windows.Forms.Padding(3);
            this.ADD.Size = new System.Drawing.Size(752, 363);
            this.ADD.TabIndex = 0;
            this.ADD.Text = "Upload";
            // 
            // gridUpload
            // 
            this.gridUpload.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.gridUpload.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.gridUpload.ColumnHeadersHeight = 40;
            this.gridUpload.GridColor = System.Drawing.Color.Black;
            this.gridUpload.Location = new System.Drawing.Point(22, 121);
            this.gridUpload.Name = "gridUpload";
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.gridUpload.RowHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.gridUpload.RowHeadersWidth = 60;
            this.gridUpload.Size = new System.Drawing.Size(678, 233);
            this.gridUpload.TabIndex = 191;
            this.gridUpload.Tag = "";
            this.gridUpload.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(85, 64);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(76, 15);
            this.label2.TabIndex = 190;
            this.label2.Text = "Upload File :";
            // 
            // txtfileuploadDt
            // 
            this.txtfileuploadDt.BackColor = System.Drawing.Color.White;
            this.txtfileuploadDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtfileuploadDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtfileuploadDt.Location = new System.Drawing.Point(179, 63);
            this.txtfileuploadDt.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.txtfileuploadDt.MaxLength = 50;
            this.txtfileuploadDt.Name = "txtfileuploadDt";
            this.txtfileuploadDt.ReadOnly = true;
            this.txtfileuploadDt.Size = new System.Drawing.Size(163, 21);
            this.txtfileuploadDt.TabIndex = 189;
            this.txtfileuploadDt.Tag = "";
            // 
            // BtnDtdownload
            // 
            this.BtnDtdownload.BackColor = System.Drawing.Color.White;
            this.BtnDtdownload.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnDtdownload.BackgroundImage")));
            this.BtnDtdownload.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnDtdownload.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnDtdownload.ForeColor = System.Drawing.Color.White;
            this.BtnDtdownload.Location = new System.Drawing.Point(521, 60);
            this.BtnDtdownload.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnDtdownload.Name = "BtnDtdownload";
            this.BtnDtdownload.Size = new System.Drawing.Size(86, 30);
            this.BtnDtdownload.TabIndex = 188;
            this.BtnDtdownload.Text = "&Download";
            this.BtnDtdownload.UseVisualStyleBackColor = false;
            this.BtnDtdownload.Click += new System.EventHandler(this.BtnDtdownload_Click);
            // 
            // BtnDtupload
            // 
            this.BtnDtupload.BackColor = System.Drawing.Color.White;
            this.BtnDtupload.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnDtupload.BackgroundImage")));
            this.BtnDtupload.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnDtupload.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnDtupload.ForeColor = System.Drawing.Color.White;
            this.BtnDtupload.Location = new System.Drawing.Point(436, 60);
            this.BtnDtupload.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnDtupload.Name = "BtnDtupload";
            this.BtnDtupload.Size = new System.Drawing.Size(75, 30);
            this.BtnDtupload.TabIndex = 187;
            this.BtnDtupload.Text = "&Upload";
            this.BtnDtupload.UseVisualStyleBackColor = false;
            this.BtnDtupload.Click += new System.EventHandler(this.BtnDtupload_Click);
            // 
            // BtnDtBrowse
            // 
            this.BtnDtBrowse.BackColor = System.Drawing.Color.White;
            this.BtnDtBrowse.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnDtBrowse.BackgroundImage")));
            this.BtnDtBrowse.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnDtBrowse.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnDtBrowse.ForeColor = System.Drawing.Color.White;
            this.BtnDtBrowse.Location = new System.Drawing.Point(352, 60);
            this.BtnDtBrowse.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnDtBrowse.Name = "BtnDtBrowse";
            this.BtnDtBrowse.Size = new System.Drawing.Size(75, 30);
            this.BtnDtBrowse.TabIndex = 186;
            this.BtnDtBrowse.Text = "&Browse..";
            this.BtnDtBrowse.UseVisualStyleBackColor = false;
            this.BtnDtBrowse.Click += new System.EventHandler(this.BtnDtBrowse_Click);
            // 
            // button5
            // 
            this.button5.BackColor = System.Drawing.Color.White;
            this.button5.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button5.BackgroundImage")));
            this.button5.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button5.ForeColor = System.Drawing.Color.White;
            this.button5.Location = new System.Drawing.Point(617, 60);
            this.button5.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.button5.Name = "button5";
            this.button5.Size = new System.Drawing.Size(75, 30);
            this.button5.TabIndex = 185;
            this.button5.Text = "&Save";
            this.button5.UseVisualStyleBackColor = false;
            this.button5.Click += new System.EventHandler(this.button5_Click);
            // 
            // CmpMonth
            // 
            this.CmpMonth.FormattingEnabled = true;
            this.CmpMonth.Items.AddRange(new object[] {
            "JAN",
            "FEB",
            "MAR",
            "APR",
            "MAY",
            "JUN",
            "JUL",
            "AUG",
            "SEP",
            "OCT",
            "NOV",
            "DEC"});
            this.CmpMonth.Location = new System.Drawing.Point(180, 23);
            this.CmpMonth.Name = "CmpMonth";
            this.CmpMonth.Size = new System.Drawing.Size(104, 23);
            this.CmpMonth.TabIndex = 184;
            this.CmpMonth.Tag = "S Schedule Month";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.MenuHighlight;
            this.label4.Location = new System.Drawing.Point(162, 26);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 183;
            this.label4.Text = "*";
            // 
            // TxtYear
            // 
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Location = new System.Drawing.Point(290, 23);
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(79, 21);
            this.TxtYear.TabIndex = 3;
            this.TxtYear.Tag = "S Schedule Year";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(30, 23);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(132, 15);
            this.label1.TabIndex = 0;
            this.label1.Text = "Schedule Mon && Year :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.Txtsearch);
            this.Edit.Controls.Add(this.label8);
            this.Edit.Controls.Add(this.Btnshowall);
            this.Edit.Controls.Add(this.GrdEditParty);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(752, 363);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // Txtsearch
            // 
            this.Txtsearch.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtsearch.Location = new System.Drawing.Point(244, 26);
            this.Txtsearch.Name = "Txtsearch";
            this.Txtsearch.Size = new System.Drawing.Size(151, 21);
            this.Txtsearch.TabIndex = 52;
            this.Txtsearch.TextChanged += new System.EventHandler(this.Txtsearch_TextChanged);
            this.Txtsearch.DoubleClick += new System.EventHandler(this.Txtsearch_DoubleClick);
            this.Txtsearch.Enter += new System.EventHandler(this.Txtsearch_Enter);
            this.Txtsearch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.Txtsearch_KeyDown);
            this.Txtsearch.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Txtsearch_KeyPress);
            this.Txtsearch.Leave += new System.EventHandler(this.Txtsearch_Leave);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(183, 28);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(46, 15);
            this.label8.TabIndex = 51;
            this.label8.Text = "Search";
            // 
            // Btnshowall
            // 
            this.Btnshowall.BackColor = System.Drawing.Color.White;
            this.Btnshowall.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnshowall.BackgroundImage")));
            this.Btnshowall.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnshowall.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnshowall.ForeColor = System.Drawing.Color.White;
            this.Btnshowall.Location = new System.Drawing.Point(418, 20);
            this.Btnshowall.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Btnshowall.Name = "Btnshowall";
            this.Btnshowall.Size = new System.Drawing.Size(75, 30);
            this.Btnshowall.TabIndex = 54;
            this.Btnshowall.Text = "Show &All";
            this.Btnshowall.UseVisualStyleBackColor = false;
            this.Btnshowall.Click += new System.EventHandler(this.Btnshowall_Click);
            // 
            // GrdEditParty
            // 
            this.GrdEditParty.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle3.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle3.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle3.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle3.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEditParty.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle3;
            this.GrdEditParty.ColumnHeadersHeight = 40;
            this.GrdEditParty.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdEditParty.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Sno,
            this.dataGridViewTextBoxColumn2,
            this.Column1,
            this.Column4,
            this.Column3});
            this.GrdEditParty.GridColor = System.Drawing.Color.Black;
            this.GrdEditParty.Location = new System.Drawing.Point(46, 89);
            this.GrdEditParty.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrdEditParty.Name = "GrdEditParty";
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle6.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle6.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle6.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle6.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle6.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdEditParty.RowHeadersDefaultCellStyle = dataGridViewCellStyle6;
            this.GrdEditParty.RowHeadersWidth = 70;
            dataGridViewCellStyle7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdEditParty.RowsDefaultCellStyle = dataGridViewCellStyle7;
            this.GrdEditParty.Size = new System.Drawing.Size(652, 219);
            this.GrdEditParty.TabIndex = 50;
            this.GrdEditParty.Tag = "";
            this.GrdEditParty.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdEditParty_CellContentClick);
            // 
            // Sno
            // 
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.Sno.DefaultCellStyle = dataGridViewCellStyle4;
            this.Sno.HeaderText = "Sl No";
            this.Sno.Name = "Sno";
            this.Sno.ReadOnly = true;
            this.Sno.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // dataGridViewTextBoxColumn2
            // 
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.dataGridViewTextBoxColumn2.DefaultCellStyle = dataGridViewCellStyle5;
            this.dataGridViewTextBoxColumn2.HeaderText = "Date";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Month";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.Width = 140;
            // 
            // Column4
            // 
            this.Column4.HeaderText = "Year";
            this.Column4.Name = "Column4";
            this.Column4.ReadOnly = true;
            this.Column4.Width = 125;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Remove";
            this.Column3.Image = ((System.Drawing.Image)(resources.GetObject("Column3.Image")));
            this.Column3.Name = "Column3";
            // 
            // dataGridViewImageColumn1
            // 
            dataGridViewCellStyle8.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle8.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle8.Format = "F2";
            dataGridViewCellStyle8.NullValue = ((object)(resources.GetObject("dataGridViewCellStyle8.NullValue")));
            this.dataGridViewImageColumn1.DefaultCellStyle = dataGridViewCellStyle8;
            this.dataGridViewImageColumn1.HeaderText = "Edit Record";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // dataGridViewImageColumn2
            // 
            dataGridViewCellStyle9.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle9.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle9.Format = "F2";
            dataGridViewCellStyle9.NullValue = ((object)(resources.GetObject("dataGridViewCellStyle9.NullValue")));
            this.dataGridViewImageColumn2.DefaultCellStyle = dataGridViewCellStyle9;
            this.dataGridViewImageColumn2.HeaderText = "Delete Record";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // openFileDialog1
            // 
            this.openFileDialog1.FileName = "openFileDialog1";
            // 
            // frmPartyExpensesUpload
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(762, 392);
            this.Controls.Add(this.TbctrlCus);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmPartyExpensesUpload";
            this.Text = "Party Expense Upload";
            this.Load += new System.EventHandler(this.frmPartyExpensesUpload_Load);
            this.TbctrlCus.ResumeLayout(false);
            this.ADD.ResumeLayout(false);
            this.ADD.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.gridUpload)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditParty)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbctrlCus;
        private System.Windows.Forms.TabPage ADD;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.ComboBox CmpMonth;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox txtfileuploadDt;
        private System.Windows.Forms.Button BtnDtdownload;
        private System.Windows.Forms.Button BtnDtupload;
        private System.Windows.Forms.Button BtnDtBrowse;
        private System.Windows.Forms.Button button5;
        private DataGridViewEx gridUpload;
        private System.Windows.Forms.OpenFileDialog openFileDialog1;
        private System.Windows.Forms.TabPage Edit;
        private DataGridViewEx GrdEditParty;
        private System.Windows.Forms.TextBox Txtsearch;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Button Btnshowall;
        private System.Windows.Forms.DataGridViewTextBoxColumn Sno;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewImageColumn Column3;
    }
}