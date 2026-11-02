namespace SWOT_MFG
{
    partial class CashEntry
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(CashEntry));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle8 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle9 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle10 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle11 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TblCash = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.Btncancel = new System.Windows.Forms.Button();
            this.Btnsubmit = new System.Windows.Forms.Button();
            this.TxtSLNO = new System.Windows.Forms.TextBox();
            this.Grdcashentry = new SWOT_MFG.DataGridViewEx();
            this.CashEntryDate = new SWOT_MFG.CalendarColumn();
            this.AccountHead = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Amount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Department = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.BeneDesc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Narration = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Drpmonth = new System.Windows.Forms.ComboBox();
            this.TxtSLDATE = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.lblpartno = new System.Windows.Forms.Label();
            this.Txtyear = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.label4 = new System.Windows.Forms.Label();
            this.Btnshowall = new System.Windows.Forms.Button();
            this.Txtsearch = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.Grdcash = new SWOT_MFG.DataGridViewEx();
            this.Sno = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.CashEntry_Month = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.CashEntry_Year = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Upload = new System.Windows.Forms.TabPage();
            this.GrdUpload = new SWOT_MFG.DataGridViewEx();
            this.BtnSave = new System.Windows.Forms.Button();
            this.BtnDtdownload = new System.Windows.Forms.Button();
            this.BtnDtupload = new System.Windows.Forms.Button();
            this.BtnDtBrowse = new System.Windows.Forms.Button();
            this.txtfileuploadDt = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.TxtUYear = new System.Windows.Forms.TextBox();
            this.CmbUMon = new System.Windows.Forms.ComboBox();
            this.label9 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();
            this.TblCash.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Grdcashentry)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Grdcash)).BeginInit();
            this.Upload.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdUpload)).BeginInit();
            this.SuspendLayout();
            // 
            // TblCash
            // 
            this.TblCash.Controls.Add(this.Add);
            this.TblCash.Controls.Add(this.Edit);
            this.TblCash.Controls.Add(this.Upload);
            this.TblCash.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TblCash.Location = new System.Drawing.Point(3, 3);
            this.TblCash.Name = "TblCash";
            this.TblCash.SelectedIndex = 0;
            this.TblCash.Size = new System.Drawing.Size(1044, 349);
            this.TblCash.TabIndex = 4;
            this.TblCash.SelectedIndexChanged += new System.EventHandler(this.TblCash_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.label6);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.Btncancel);
            this.Add.Controls.Add(this.Btnsubmit);
            this.Add.Controls.Add(this.TxtSLNO);
            this.Add.Controls.Add(this.Grdcashentry);
            this.Add.Controls.Add(this.Drpmonth);
            this.Add.Controls.Add(this.TxtSLDATE);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.lblpartno);
            this.Add.Controls.Add(this.Txtyear);
            this.Add.Controls.Add(this.label1);
            this.Add.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1036, 323);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.ForeColor = System.Drawing.Color.DarkBlue;
            this.label6.Location = new System.Drawing.Point(184, 47);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(12, 15);
            this.label6.TabIndex = 48;
            this.label6.Text = "*";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.ForeColor = System.Drawing.Color.RoyalBlue;
            this.label5.Location = new System.Drawing.Point(542, 66);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(126, 15);
            this.label5.TabIndex = 47;
            this.label5.Text = "Press F3 Insert a Row";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.ForeColor = System.Drawing.Color.RoyalBlue;
            this.label2.Location = new System.Drawing.Point(398, 66);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(122, 15);
            this.label2.TabIndex = 46;
            this.label2.Text = "Press F2 Delete Row";
            // 
            // Btncancel
            // 
            this.Btncancel.BackColor = System.Drawing.Color.White;
            this.Btncancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btncancel.BackgroundImage")));
            this.Btncancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btncancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btncancel.ForeColor = System.Drawing.Color.White;
            this.Btncancel.Location = new System.Drawing.Point(521, 273);
            this.Btncancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Btncancel.Name = "Btncancel";
            this.Btncancel.Size = new System.Drawing.Size(100, 34);
            this.Btncancel.TabIndex = 6;
            this.Btncancel.Text = "&Cancel";
            this.Btncancel.UseVisualStyleBackColor = false;
            this.Btncancel.Click += new System.EventHandler(this.Btncancel_Click_1);
            // 
            // Btnsubmit
            // 
            this.Btnsubmit.BackColor = System.Drawing.Color.White;
            this.Btnsubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnsubmit.BackgroundImage")));
            this.Btnsubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnsubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnsubmit.ForeColor = System.Drawing.Color.White;
            this.Btnsubmit.Location = new System.Drawing.Point(416, 273);
            this.Btnsubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Btnsubmit.Name = "Btnsubmit";
            this.Btnsubmit.Size = new System.Drawing.Size(100, 34);
            this.Btnsubmit.TabIndex = 5;
            this.Btnsubmit.Text = "&Submit";
            this.Btnsubmit.UseVisualStyleBackColor = false;
            this.Btnsubmit.Click += new System.EventHandler(this.Btnsubmit_Click);
            // 
            // TxtSLNO
            // 
            this.TxtSLNO.BackColor = System.Drawing.Color.White;
            this.TxtSLNO.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLNO.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLNO.Location = new System.Drawing.Point(202, 18);
            this.TxtSLNO.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtSLNO.Name = "TxtSLNO";
            this.TxtSLNO.ReadOnly = true;
            this.TxtSLNO.Size = new System.Drawing.Size(145, 21);
            this.TxtSLNO.TabIndex = 15;
            this.TxtSLNO.Tag = "N Sl No";
            // 
            // Grdcashentry
            // 
            this.Grdcashentry.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.Grdcashentry.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.Grdcashentry.ColumnHeadersHeight = 40;
            this.Grdcashentry.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.Grdcashentry.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.CashEntryDate,
            this.AccountHead,
            this.Column1,
            this.Amount,
            this.Department,
            this.Column4,
            this.BeneDesc,
            this.Narration});
            this.Grdcashentry.GridColor = System.Drawing.Color.Black;
            this.Grdcashentry.Location = new System.Drawing.Point(5, 84);
            this.Grdcashentry.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.Grdcashentry.Name = "Grdcashentry";
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle3.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle3.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle3.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle3.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.Grdcashentry.RowHeadersDefaultCellStyle = dataGridViewCellStyle3;
            this.Grdcashentry.RowHeadersWidth = 70;
            dataGridViewCellStyle4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Grdcashentry.RowsDefaultCellStyle = dataGridViewCellStyle4;
            this.Grdcashentry.Size = new System.Drawing.Size(1028, 180);
            this.Grdcashentry.TabIndex = 3;
            this.Grdcashentry.Tag = "SSSNSSSS";
            this.Grdcashentry.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.Grdcashentry_CellContentClick);
            this.Grdcashentry.CellContentDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.Grdcashentry_CellContentDoubleClick);
            this.Grdcashentry.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.Grdcashentry_CellDoubleClick);
            this.Grdcashentry.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.Grdcashentry_RowsAdded);
            this.Grdcashentry.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.Grdcashentry_RowsRemoved);
            this.Grdcashentry.DoubleClick += new System.EventHandler(this.Grdcashentry_DoubleClick);
            this.Grdcashentry.KeyDown += new System.Windows.Forms.KeyEventHandler(this.Grdcashentry_KeyDown);
            this.Grdcashentry.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Grdcashentry_KeyPress);
            // 
            // CashEntryDate
            // 
            this.CashEntryDate.HeaderText = "CashEntry Date";
            this.CashEntryDate.Name = "CashEntryDate";
            this.CashEntryDate.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.CashEntryDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // AccountHead
            // 
            this.AccountHead.HeaderText = "Account Head";
            this.AccountHead.Name = "AccountHead";
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Account Name";
            this.Column1.Name = "Column1";
            this.Column1.Width = 150;
            // 
            // Amount
            // 
            this.Amount.AllowNegative = false;
            this.Amount.DecimalLength = 2;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle2.Format = "F2";
            this.Amount.DefaultCellStyle = dataGridViewCellStyle2;
            this.Amount.HeaderText = "Amount";
            this.Amount.Name = "Amount";
            this.Amount.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // Department
            // 
            this.Department.HeaderText = "Department";
            this.Department.Name = "Department";
            // 
            // Column4
            // 
            this.Column4.HeaderText = "Department Name";
            this.Column4.Name = "Column4";
            // 
            // BeneDesc
            // 
            this.BeneDesc.HeaderText = "Bene Desc";
            this.BeneDesc.Name = "BeneDesc";
            this.BeneDesc.Width = 200;
            // 
            // Narration
            // 
            this.Narration.HeaderText = "Narration";
            this.Narration.Name = "Narration";
            // 
            // Drpmonth
            // 
            this.Drpmonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.Drpmonth.FormattingEnabled = true;
            this.Drpmonth.Items.AddRange(new object[] {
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
            this.Drpmonth.Location = new System.Drawing.Point(202, 45);
            this.Drpmonth.Name = "Drpmonth";
            this.Drpmonth.Size = new System.Drawing.Size(68, 23);
            this.Drpmonth.TabIndex = 45;
            this.Drpmonth.Tag = "S Cash Entry Month";
            // 
            // TxtSLDATE
            // 
            this.TxtSLDATE.BackColor = System.Drawing.Color.White;
            this.TxtSLDATE.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLDATE.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLDATE.Location = new System.Drawing.Point(510, 22);
            this.TxtSLDATE.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtSLDATE.Name = "TxtSLDATE";
            this.TxtSLDATE.ReadOnly = true;
            this.TxtSLDATE.Size = new System.Drawing.Size(154, 21);
            this.TxtSLDATE.TabIndex = 19;
            this.TxtSLDATE.Tag = "";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(443, 24);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(51, 15);
            this.label3.TabIndex = 20;
            this.label3.Text = "Sl date :";
            // 
            // lblpartno
            // 
            this.lblpartno.AutoSize = true;
            this.lblpartno.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblpartno.Location = new System.Drawing.Point(122, 24);
            this.lblpartno.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblpartno.Name = "lblpartno";
            this.lblpartno.Size = new System.Drawing.Size(43, 15);
            this.lblpartno.TabIndex = 16;
            this.lblpartno.Text = "Sl No :";
            // 
            // Txtyear
            // 
            this.Txtyear.BackColor = System.Drawing.Color.White;
            this.Txtyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtyear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Txtyear.Location = new System.Drawing.Point(277, 45);
            this.Txtyear.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.Txtyear.Name = "Txtyear";
            this.Txtyear.Size = new System.Drawing.Size(70, 21);
            this.Txtyear.TabIndex = 22;
            this.Txtyear.Tag = "S Cash Entry Month & Year";
            this.Txtyear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Txtyear_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(48, 48);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(136, 15);
            this.label1.TabIndex = 18;
            this.label1.Text = "Cash Entry Moth &Year :  ";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.label4);
            this.Edit.Controls.Add(this.Btnshowall);
            this.Edit.Controls.Add(this.Txtsearch);
            this.Edit.Controls.Add(this.label8);
            this.Edit.Controls.Add(this.Grdcash);
            this.Edit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1036, 323);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(357, 29);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(0, 15);
            this.label4.TabIndex = 44;
            // 
            // Btnshowall
            // 
            this.Btnshowall.BackColor = System.Drawing.Color.White;
            this.Btnshowall.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnshowall.BackgroundImage")));
            this.Btnshowall.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnshowall.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnshowall.ForeColor = System.Drawing.Color.White;
            this.Btnshowall.Location = new System.Drawing.Point(407, 27);
            this.Btnshowall.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Btnshowall.Name = "Btnshowall";
            this.Btnshowall.Size = new System.Drawing.Size(75, 30);
            this.Btnshowall.TabIndex = 43;
            this.Btnshowall.Text = "Show &All";
            this.Btnshowall.UseVisualStyleBackColor = false;
            this.Btnshowall.Click += new System.EventHandler(this.Btnshowall_Click);
            // 
            // Txtsearch
            // 
            this.Txtsearch.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtsearch.Location = new System.Drawing.Point(206, 29);
            this.Txtsearch.Name = "Txtsearch";
            this.Txtsearch.Size = new System.Drawing.Size(151, 21);
            this.Txtsearch.TabIndex = 41;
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
            this.label8.Location = new System.Drawing.Point(144, 31);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(46, 15);
            this.label8.TabIndex = 40;
            this.label8.Text = "Search";
            // 
            // Grdcash
            // 
            this.Grdcash.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.Grdcash.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.Grdcash.ColumnHeadersHeight = 40;
            this.Grdcash.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.Grdcash.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Sno,
            this.dataGridViewTextBoxColumn2,
            this.CashEntry_Month,
            this.CashEntry_Year,
            this.Column2,
            this.Column3});
            this.Grdcash.GridColor = System.Drawing.Color.Black;
            this.Grdcash.Location = new System.Drawing.Point(61, 62);
            this.Grdcash.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.Grdcash.Name = "Grdcash";
            dataGridViewCellStyle8.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle8.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle8.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle8.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle8.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle8.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.Grdcash.RowHeadersDefaultCellStyle = dataGridViewCellStyle8;
            this.Grdcash.RowHeadersWidth = 70;
            dataGridViewCellStyle9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Grdcash.RowsDefaultCellStyle = dataGridViewCellStyle9;
            this.Grdcash.Size = new System.Drawing.Size(849, 227);
            this.Grdcash.TabIndex = 4;
            this.Grdcash.Tag = "";
            this.Grdcash.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.Grdcash_CellContentClick);
            // 
            // Sno
            // 
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.Sno.DefaultCellStyle = dataGridViewCellStyle6;
            this.Sno.HeaderText = "SLNo";
            this.Sno.Name = "Sno";
            this.Sno.ReadOnly = true;
            this.Sno.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Sno.Width = 125;
            // 
            // dataGridViewTextBoxColumn2
            // 
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.dataGridViewTextBoxColumn2.DefaultCellStyle = dataGridViewCellStyle7;
            this.dataGridViewTextBoxColumn2.HeaderText = "SLDATE";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 200;
            // 
            // CashEntry_Month
            // 
            this.CashEntry_Month.HeaderText = "CashEntry_Month";
            this.CashEntry_Month.Name = "CashEntry_Month";
            this.CashEntry_Month.ReadOnly = true;
            // 
            // CashEntry_Year
            // 
            this.CashEntry_Year.HeaderText = "CashEntry_Year";
            this.CashEntry_Year.Name = "CashEntry_Year";
            this.CashEntry_Year.ReadOnly = true;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Edit";
            this.Column2.Image = ((System.Drawing.Image)(resources.GetObject("Column2.Image")));
            this.Column2.Name = "Column2";
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Delete";
            this.Column3.Image = ((System.Drawing.Image)(resources.GetObject("Column3.Image")));
            this.Column3.Name = "Column3";
            // 
            // Upload
            // 
            this.Upload.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Upload.Controls.Add(this.GrdUpload);
            this.Upload.Controls.Add(this.BtnSave);
            this.Upload.Controls.Add(this.BtnDtdownload);
            this.Upload.Controls.Add(this.BtnDtupload);
            this.Upload.Controls.Add(this.BtnDtBrowse);
            this.Upload.Controls.Add(this.txtfileuploadDt);
            this.Upload.Controls.Add(this.label10);
            this.Upload.Controls.Add(this.TxtUYear);
            this.Upload.Controls.Add(this.CmbUMon);
            this.Upload.Controls.Add(this.label9);
            this.Upload.Controls.Add(this.label7);
            this.Upload.Location = new System.Drawing.Point(4, 22);
            this.Upload.Name = "Upload";
            this.Upload.Size = new System.Drawing.Size(1036, 323);
            this.Upload.TabIndex = 2;
            this.Upload.Text = "Upload";
            // 
            // GrdUpload
            // 
            this.GrdUpload.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle10.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle10.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle10.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle10.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle10.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle10.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle10.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdUpload.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle10;
            this.GrdUpload.ColumnHeadersHeight = 40;
            this.GrdUpload.GridColor = System.Drawing.Color.Black;
            this.GrdUpload.Location = new System.Drawing.Point(20, 97);
            this.GrdUpload.Name = "GrdUpload";
            dataGridViewCellStyle11.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle11.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle11.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle11.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle11.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle11.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle11.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdUpload.RowHeadersDefaultCellStyle = dataGridViewCellStyle11;
            this.GrdUpload.RowHeadersWidth = 60;
            this.GrdUpload.Size = new System.Drawing.Size(995, 215);
            this.GrdUpload.TabIndex = 197;
            this.GrdUpload.Tag = "";
            this.GrdUpload.Visible = false;
            // 
            // BtnSave
            // 
            this.BtnSave.BackColor = System.Drawing.Color.White;
            this.BtnSave.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSave.BackgroundImage")));
            this.BtnSave.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSave.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSave.ForeColor = System.Drawing.Color.White;
            this.BtnSave.Location = new System.Drawing.Point(587, 49);
            this.BtnSave.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnSave.Name = "BtnSave";
            this.BtnSave.Size = new System.Drawing.Size(75, 30);
            this.BtnSave.TabIndex = 196;
            this.BtnSave.Text = "&Save";
            this.BtnSave.UseVisualStyleBackColor = false;
            this.BtnSave.Click += new System.EventHandler(this.BtnSave_Click);
            // 
            // BtnDtdownload
            // 
            this.BtnDtdownload.BackColor = System.Drawing.Color.White;
            this.BtnDtdownload.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnDtdownload.BackgroundImage")));
            this.BtnDtdownload.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnDtdownload.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnDtdownload.ForeColor = System.Drawing.Color.White;
            this.BtnDtdownload.Location = new System.Drawing.Point(491, 49);
            this.BtnDtdownload.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnDtdownload.Name = "BtnDtdownload";
            this.BtnDtdownload.Size = new System.Drawing.Size(86, 30);
            this.BtnDtdownload.TabIndex = 195;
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
            this.BtnDtupload.Location = new System.Drawing.Point(406, 49);
            this.BtnDtupload.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnDtupload.Name = "BtnDtupload";
            this.BtnDtupload.Size = new System.Drawing.Size(75, 30);
            this.BtnDtupload.TabIndex = 194;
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
            this.BtnDtBrowse.Location = new System.Drawing.Point(321, 49);
            this.BtnDtBrowse.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnDtBrowse.Name = "BtnDtBrowse";
            this.BtnDtBrowse.Size = new System.Drawing.Size(75, 30);
            this.BtnDtBrowse.TabIndex = 193;
            this.BtnDtBrowse.Text = "&Browse..";
            this.BtnDtBrowse.UseVisualStyleBackColor = false;
            this.BtnDtBrowse.Click += new System.EventHandler(this.BtnDtBrowse_Click);
            // 
            // txtfileuploadDt
            // 
            this.txtfileuploadDt.BackColor = System.Drawing.Color.White;
            this.txtfileuploadDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtfileuploadDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtfileuploadDt.Location = new System.Drawing.Point(148, 55);
            this.txtfileuploadDt.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.txtfileuploadDt.MaxLength = 50;
            this.txtfileuploadDt.Name = "txtfileuploadDt";
            this.txtfileuploadDt.ReadOnly = true;
            this.txtfileuploadDt.Size = new System.Drawing.Size(163, 21);
            this.txtfileuploadDt.TabIndex = 192;
            this.txtfileuploadDt.Tag = "";
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Location = new System.Drawing.Point(61, 56);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(66, 13);
            this.label10.TabIndex = 191;
            this.label10.Text = "Upload File :";
            // 
            // TxtUYear
            // 
            this.TxtUYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtUYear.Location = new System.Drawing.Point(272, 14);
            this.TxtUYear.Name = "TxtUYear";
            this.TxtUYear.Size = new System.Drawing.Size(79, 20);
            this.TxtUYear.TabIndex = 186;
            this.TxtUYear.Tag = "";
            // 
            // CmbUMon
            // 
            this.CmbUMon.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbUMon.FormattingEnabled = true;
            this.CmbUMon.Items.AddRange(new object[] {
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
            this.CmbUMon.Location = new System.Drawing.Point(152, 14);
            this.CmbUMon.Name = "CmbUMon";
            this.CmbUMon.Size = new System.Drawing.Size(104, 21);
            this.CmbUMon.TabIndex = 185;
            this.CmbUMon.Tag = "";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.SystemColors.MenuHighlight;
            this.label9.Location = new System.Drawing.Point(138, 18);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(12, 15);
            this.label9.TabIndex = 184;
            this.label9.Text = "*";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(3, 17);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(116, 13);
            this.label7.TabIndex = 1;
            this.label7.Text = "Schedule Mon && Year :";
            // 
            // openFileDialog1
            // 
            this.openFileDialog1.FileName = "openFileDialog1";
            // 
            // CashEntry
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1047, 412);
            this.Controls.Add(this.TblCash);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "CashEntry";
            this.Text = "Cash Entry";
            this.Load += new System.EventHandler(this.CashEntry_Load_1);
            this.TblCash.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Grdcashentry)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Grdcash)).EndInit();
            this.Upload.ResumeLayout(false);
            this.Upload.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdUpload)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TblCash;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Button Btnsubmit;
        private System.Windows.Forms.Button Btncancel;
        private System.Windows.Forms.TextBox Txtyear;
        private SWOT_MFG.DataGridViewEx Grdcashentry;
        private System.Windows.Forms.TextBox TxtSLDATE;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtSLNO;
        private System.Windows.Forms.Label lblpartno;
        private System.Windows.Forms.TabPage Edit;
        private SWOT_MFG.DataGridViewEx Grdcash;
        private System.Windows.Forms.ComboBox Drpmonth;
        private System.Windows.Forms.Button Btnshowall;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox Txtsearch;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TabPage Upload;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.ComboBox CmbUMon;
        private System.Windows.Forms.TextBox TxtUYear;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.TextBox txtfileuploadDt;
        private System.Windows.Forms.Button BtnDtBrowse;
        private System.Windows.Forms.Button BtnDtupload;
        private System.Windows.Forms.Button BtnDtdownload;
        private System.Windows.Forms.Button BtnSave;
        private DataGridViewEx GrdUpload;
        private System.Windows.Forms.OpenFileDialog openFileDialog1;
        private CalendarColumn CashEntryDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn AccountHead;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private TNumEditDataGridViewColumn Amount;
        private System.Windows.Forms.DataGridViewTextBoxColumn Department;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewTextBoxColumn BeneDesc;
        private System.Windows.Forms.DataGridViewTextBoxColumn Narration;
        private System.Windows.Forms.DataGridViewTextBoxColumn Sno;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn CashEntry_Month;
        private System.Windows.Forms.DataGridViewTextBoxColumn CashEntry_Year;
        private System.Windows.Forms.DataGridViewImageColumn Column2;
        private System.Windows.Forms.DataGridViewImageColumn Column3;
    }
}