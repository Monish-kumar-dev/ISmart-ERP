namespace SWOT_MFG
{
    partial class FrmCashBank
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCashBank));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TpCash = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblGrdF1Help = new System.Windows.Forms.Label();
            this.CmbAccountType = new System.Windows.Forms.ComboBox();
            this.label5 = new System.Windows.Forms.Label();
            this.LblDeleteF2 = new System.Windows.Forms.Label();
            this.LblRowInsert = new System.Windows.Forms.Label();
            this.GrdCash = new SWOT_MFG.DataGridViewEx();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.CurrencyCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.CurrencyType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column9 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.label3 = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.label2 = new System.Windows.Forms.Label();
            this.LblEditF1 = new System.Windows.Forms.Label();
            this.TxtSAccountType = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdSCashBank = new SWOT_MFG.DataGridViewEx();
            this.Column6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.LeaveRquestNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveRquestDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveFrom = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveTo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TpCash.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCash)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSCashBank)).BeginInit();
            this.SuspendLayout();
            // 
            // TpCash
            // 
            this.TpCash.Controls.Add(this.Add);
            this.TpCash.Controls.Add(this.Edit);
            this.TpCash.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TpCash.Location = new System.Drawing.Point(-5, -3);
            this.TpCash.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TpCash.Name = "TpCash";
            this.TpCash.SelectedIndex = 0;
            this.TpCash.Size = new System.Drawing.Size(1168, 536);
            this.TpCash.TabIndex = 24;
            this.TpCash.SelectedIndexChanged += new System.EventHandler(this.TpCash_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.LblGrdF1Help);
            this.Add.Controls.Add(this.CmbAccountType);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.LblDeleteF2);
            this.Add.Controls.Add(this.LblRowInsert);
            this.Add.Controls.Add(this.GrdCash);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(1160, 508);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // LblGrdF1Help
            // 
            this.LblGrdF1Help.AutoSize = true;
            this.LblGrdF1Help.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGrdF1Help.ForeColor = System.Drawing.Color.Blue;
            this.LblGrdF1Help.Location = new System.Drawing.Point(98, 53);
            this.LblGrdF1Help.Name = "LblGrdF1Help";
            this.LblGrdF1Help.Size = new System.Drawing.Size(105, 15);
            this.LblGrdF1Help.TabIndex = 80;
            this.LblGrdF1Help.Text = "Press F1 For Help";
            this.LblGrdF1Help.Visible = false;
            // 
            // CmbAccountType
            // 
            this.CmbAccountType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbAccountType.FormattingEnabled = true;
            this.CmbAccountType.Items.AddRange(new object[] {
            "Cash A/C",
            "Bank A/C",
            "ADVANCE"});
            this.CmbAccountType.Location = new System.Drawing.Point(147, 16);
            this.CmbAccountType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbAccountType.Name = "CmbAccountType";
            this.CmbAccountType.Size = new System.Drawing.Size(123, 23);
            this.CmbAccountType.TabIndex = 79;
            this.CmbAccountType.Tag = "S Account Type";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(274, 18);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(12, 15);
            this.label5.TabIndex = 78;
            this.label5.Text = "*";
            // 
            // LblDeleteF2
            // 
            this.LblDeleteF2.AutoSize = true;
            this.LblDeleteF2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeleteF2.ForeColor = System.Drawing.Color.Blue;
            this.LblDeleteF2.Location = new System.Drawing.Point(982, 53);
            this.LblDeleteF2.Name = "LblDeleteF2";
            this.LblDeleteF2.Size = new System.Drawing.Size(139, 15);
            this.LblDeleteF2.TabIndex = 76;
            this.LblDeleteF2.Text = "Press F2 To Delete Row";
            this.LblDeleteF2.Visible = false;
            // 
            // LblRowInsert
            // 
            this.LblRowInsert.AutoSize = true;
            this.LblRowInsert.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowInsert.ForeColor = System.Drawing.Color.Blue;
            this.LblRowInsert.Location = new System.Drawing.Point(535, 53);
            this.LblRowInsert.Name = "LblRowInsert";
            this.LblRowInsert.Size = new System.Drawing.Size(133, 15);
            this.LblRowInsert.TabIndex = 75;
            this.LblRowInsert.Text = "Press F3 To Insert Row";
            this.LblRowInsert.Visible = false;
            // 
            // GrdCash
            // 
            this.GrdCash.BackgroundColor = System.Drawing.Color.White;
            this.GrdCash.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdCash.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdCash.ColumnHeadersHeight = 40;
            this.GrdCash.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdCash.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column1,
            this.Column2,
            this.CurrencyCode,
            this.CurrencyType,
            this.Column3,
            this.Column4,
            this.Column5,
            this.Column8,
            this.Column9});
            this.GrdCash.GridColor = System.Drawing.Color.Black;
            this.GrdCash.Location = new System.Drawing.Point(10, 76);
            this.GrdCash.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdCash.Name = "GrdCash";
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdCash.RowHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdCash.RowHeadersWidth = 70;
            this.GrdCash.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdCash.Size = new System.Drawing.Size(1141, 376);
            this.GrdCash.TabIndex = 57;
            this.GrdCash.Tag = "SSOSOOOOO";
            this.GrdCash.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdCash_CellDoubleClick);
            this.GrdCash.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdCash_CellLeave);
            this.GrdCash.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdCash_KeyDown);
            this.GrdCash.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdCash_KeyPress);
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Account Code";
            this.Column1.Name = "Column1";
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Account Name";
            this.Column2.Name = "Column2";
            this.Column2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column2.Width = 250;
            // 
            // CurrencyCode
            // 
            this.CurrencyCode.HeaderText = "Currency Code";
            this.CurrencyCode.Name = "CurrencyCode";
            this.CurrencyCode.ReadOnly = true;
            this.CurrencyCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.CurrencyCode.Visible = false;
            // 
            // CurrencyType
            // 
            this.CurrencyType.HeaderText = "Currency Type";
            this.CurrencyType.Name = "CurrencyType";
            this.CurrencyType.ReadOnly = true;
            this.CurrencyType.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.CurrencyType.Width = 200;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Account No";
            this.Column3.Name = "Column3";
            this.Column3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column4
            // 
            this.Column4.HeaderText = "Branch Name";
            this.Column4.Name = "Column4";
            this.Column4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column5
            // 
            this.Column5.HeaderText = "IFSC Code";
            this.Column5.Name = "Column5";
            this.Column5.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column8
            // 
            this.Column8.HeaderText = "Bank Address & Phone";
            this.Column8.Name = "Column8";
            this.Column8.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column9
            // 
            this.Column9.HeaderText = "Contact Name";
            this.Column9.Name = "Column9";
            this.Column9.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(58, 18);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(85, 15);
            this.label3.TabIndex = 48;
            this.label3.Text = "Account Type :";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(1030, 484);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 42;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(487, 464);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 31;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(587, 464);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 32;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.label2);
            this.Edit.Controls.Add(this.LblEditF1);
            this.Edit.Controls.Add(this.TxtSAccountType);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.GrdSCashBank);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(1160, 508);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(313, 17);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(85, 15);
            this.label2.TabIndex = 56;
            this.label2.Text = "Account Type :";
            // 
            // LblEditF1
            // 
            this.LblEditF1.AutoSize = true;
            this.LblEditF1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEditF1.ForeColor = System.Drawing.Color.Blue;
            this.LblEditF1.Location = new System.Drawing.Point(515, 16);
            this.LblEditF1.Name = "LblEditF1";
            this.LblEditF1.Size = new System.Drawing.Size(105, 15);
            this.LblEditF1.TabIndex = 55;
            this.LblEditF1.Text = "Press F1 For Help";
            this.LblEditF1.Visible = false;
            // 
            // TxtSAccountType
            // 
            this.TxtSAccountType.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSAccountType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSAccountType.Location = new System.Drawing.Point(401, 15);
            this.TxtSAccountType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSAccountType.MaxLength = 100;
            this.TxtSAccountType.Name = "TxtSAccountType";
            this.TxtSAccountType.ReadOnly = true;
            this.TxtSAccountType.Size = new System.Drawing.Size(110, 21);
            this.TxtSAccountType.TabIndex = 53;
            this.TxtSAccountType.Tag = "";
            this.TxtSAccountType.TextChanged += new System.EventHandler(this.TxtSAccountType_TextChanged);
            this.TxtSAccountType.DoubleClick += new System.EventHandler(this.TxtSAccountType_DoubleClick);
            this.TxtSAccountType.Enter += new System.EventHandler(this.TxtSAccountType_Enter);
            this.TxtSAccountType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSAccountType_KeyDown);
            this.TxtSAccountType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSAccountType_KeyPress);
            this.TxtSAccountType.Leave += new System.EventHandler(this.TxtSAccountType_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(772, 7);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 3;
            this.BtnShowAll.Text = "Sho&w All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdSCashBank
            // 
            this.GrdSCashBank.BackgroundColor = System.Drawing.Color.White;
            this.GrdSCashBank.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle3.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle3.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle3.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle3.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSCashBank.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle3;
            this.GrdSCashBank.ColumnHeadersHeight = 40;
            this.GrdSCashBank.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSCashBank.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column6,
            this.Column7,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSCashBank.GridColor = System.Drawing.Color.Black;
            this.GrdSCashBank.Location = new System.Drawing.Point(272, 58);
            this.GrdSCashBank.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdSCashBank.Name = "GrdSCashBank";
            this.GrdSCashBank.RowHeadersWidth = 70;
            this.GrdSCashBank.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSCashBank.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSCashBank.Size = new System.Drawing.Size(615, 412);
            this.GrdSCashBank.TabIndex = 0;
            this.GrdSCashBank.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSCashBank_CellContentClick);
            this.GrdSCashBank.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSCashBank_RowsAdded);
            this.GrdSCashBank.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSCashBank_RowsRemoved);
            // 
            // Column6
            // 
            this.Column6.HeaderText = "Account Type";
            this.Column6.Name = "Column6";
            this.Column6.ReadOnly = true;
            this.Column6.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column6.Width = 180;
            // 
            // Column7
            // 
            this.Column7.HeaderText = "Acount Code";
            this.Column7.Name = "Column7";
            this.Column7.ReadOnly = true;
            this.Column7.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column7.Width = 180;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Width = 80;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Width = 80;
            // 
            // LeaveRquestNo
            // 
            this.LeaveRquestNo.HeaderText = "Leave Rquest No";
            this.LeaveRquestNo.Name = "LeaveRquestNo";
            this.LeaveRquestNo.ReadOnly = true;
            this.LeaveRquestNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveRquestNo.Width = 125;
            // 
            // LeaveRquestDate
            // 
            this.LeaveRquestDate.HeaderText = "Leave Rquest Date";
            this.LeaveRquestDate.Name = "LeaveRquestDate";
            this.LeaveRquestDate.ReadOnly = true;
            this.LeaveRquestDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveRquestDate.Width = 125;
            // 
            // LeaveType
            // 
            this.LeaveType.HeaderText = "Leave Type";
            this.LeaveType.Name = "LeaveType";
            this.LeaveType.ReadOnly = true;
            this.LeaveType.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveType.Width = 150;
            // 
            // LeaveFrom
            // 
            this.LeaveFrom.HeaderText = "Leave From";
            this.LeaveFrom.Name = "LeaveFrom";
            this.LeaveFrom.ReadOnly = true;
            this.LeaveFrom.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // LeaveTo
            // 
            this.LeaveTo.HeaderText = "LeaveTo";
            this.LeaveTo.Name = "LeaveTo";
            this.LeaveTo.ReadOnly = true;
            this.LeaveTo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // FrmCashBank
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1161, 532);
            this.Controls.Add(this.TpCash);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCashBank";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Cash ";
            this.Activated += new System.EventHandler(this.FrmCashBank_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCashBank_FormClosing);
            this.Load += new System.EventHandler(this.FrmCashBank_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmCashBank_KeyPress);
            this.TpCash.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCash)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSCashBank)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TpCash;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private DataGridViewEx GrdSCashBank;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveRquestNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveRquestDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveType;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveFrom;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveTo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtSAccountType;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.ComboBox CmbAccountType;
        private System.Windows.Forms.Label LblDeleteF2;
        private System.Windows.Forms.Label LblRowInsert;
        private DataGridViewEx GrdCash;
        private System.Windows.Forms.Label LblGrdF1Help;
        private System.Windows.Forms.Label LblEditF1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn CurrencyCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn CurrencyType;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column3;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column5;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column8;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column9;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column6;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column7;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}