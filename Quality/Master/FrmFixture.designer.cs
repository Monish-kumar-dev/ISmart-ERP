namespace SWOT_MFG
{
    partial class FrmFixture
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmFixture));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TbFixture = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.TxtFix = new System.Windows.Forms.TextBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.lblmantory = new System.Windows.Forms.Label();
            this.GrdFixture = new SWOT_MFG.DataGridViewEx();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.CustomerPartNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.LblInsRow = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.LblType = new System.Windows.Forms.Label();
            this.LblFixCode = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.LblRate = new System.Windows.Forms.Label();
            this.LblLife = new System.Windows.Forms.Label();
            this.TxtMake = new System.Windows.Forms.TextBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblPurDate = new System.Windows.Forms.Label();
            this.TxtRate = new System.Windows.Forms.TextBox();
            this.LblMake = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblDate = new System.Windows.Forms.Label();
            this.TxtLife = new System.Windows.Forms.TextBox();
            this.LblFixName = new System.Windows.Forms.Label();
            this.CmbLifeType = new System.Windows.Forms.ComboBox();
            this.TxtJigFixName = new System.Windows.Forms.TextBox();
            this.TxtPurDate = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.groupBox6 = new System.Windows.Forms.GroupBox();
            this.CmbPageSize = new System.Windows.Forms.ComboBox();
            this.Page = new System.Windows.Forms.Label();
            this.label22 = new System.Windows.Forms.Label();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnGo = new System.Windows.Forms.Button();
            this.TxtPageNo = new System.Windows.Forms.TextBox();
            this.lblPageDesc = new System.Windows.Forms.Label();
            this.GrdOperation = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.lblEdit = new System.Windows.Forms.Label();
            this.LblSUOMCode = new System.Windows.Forms.Label();
            this.TxtSJigCode = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TbFixture.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdFixture)).BeginInit();
            this.Edit.SuspendLayout();
            this.groupBox6.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOperation)).BeginInit();
            this.SuspendLayout();
            // 
            // TbFixture
            // 
            this.TbFixture.Controls.Add(this.Add);
            this.TbFixture.Controls.Add(this.Edit);
            this.TbFixture.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbFixture.Location = new System.Drawing.Point(1, -3);
            this.TbFixture.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TbFixture.Name = "TbFixture";
            this.TbFixture.SelectedIndex = 0;
            this.TbFixture.Size = new System.Drawing.Size(843, 410);
            this.TbFixture.TabIndex = 0;
            this.TbFixture.SelectedIndexChanged += new System.EventHandler(this.TbFixture_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.TxtFix);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.lblmantory);
            this.Add.Controls.Add(this.GrdFixture);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Controls.Add(this.LblInsRow);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.LblDelRow);
            this.Add.Controls.Add(this.CmbType);
            this.Add.Controls.Add(this.LblType);
            this.Add.Controls.Add(this.LblFixCode);
            this.Add.Controls.Add(this.LblS3);
            this.Add.Controls.Add(this.LblRate);
            this.Add.Controls.Add(this.LblLife);
            this.Add.Controls.Add(this.TxtMake);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.LblPurDate);
            this.Add.Controls.Add(this.TxtRate);
            this.Add.Controls.Add(this.LblMake);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.LblDate);
            this.Add.Controls.Add(this.TxtLife);
            this.Add.Controls.Add(this.LblFixName);
            this.Add.Controls.Add(this.CmbLifeType);
            this.Add.Controls.Add(this.TxtJigFixName);
            this.Add.Controls.Add(this.TxtPurDate);
            this.Add.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(835, 382);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // TxtFix
            // 
            this.TxtFix.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFix.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFix.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFix.Location = new System.Drawing.Point(114, 36);
            this.TxtFix.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtFix.MaxLength = 20;
            this.TxtFix.Name = "TxtFix";
            this.TxtFix.Size = new System.Drawing.Size(110, 21);
            this.TxtFix.TabIndex = 407;
            this.TxtFix.Tag = " ";
            this.TxtFix.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtFix.Leave += new System.EventHandler(this.TxtFix_Leave);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(325, 306);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 36);
            this.BtnCancel.TabIndex = 9;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(226, 306);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 36);
            this.BtnSubmit.TabIndex = 8;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // lblmantory
            // 
            this.lblmantory.AutoSize = true;
            this.lblmantory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblmantory.ForeColor = System.Drawing.Color.Blue;
            this.lblmantory.Location = new System.Drawing.Point(481, 316);
            this.lblmantory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblmantory.Name = "lblmantory";
            this.lblmantory.Size = new System.Drawing.Size(109, 15);
            this.lblmantory.TabIndex = 0;
            this.lblmantory.Text = "* Mandatory Fields";
            // 
            // GrdFixture
            // 
            this.GrdFixture.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdFixture.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdFixture.ColumnHeadersHeight = 40;
            this.GrdFixture.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdFixture.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column1,
            this.Column2,
            this.CustomerPartNo});
            this.GrdFixture.GridColor = System.Drawing.Color.Black;
            this.GrdFixture.Location = new System.Drawing.Point(8, 138);
            this.GrdFixture.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdFixture.Name = "GrdFixture";
            this.GrdFixture.ReadOnly = true;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle3.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle3.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle3.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle3.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdFixture.RowHeadersDefaultCellStyle = dataGridViewCellStyle3;
            this.GrdFixture.RowHeadersWidth = 70;
            this.GrdFixture.Size = new System.Drawing.Size(822, 157);
            this.GrdFixture.TabIndex = 7;
            this.GrdFixture.Tag = "SSO";
            this.GrdFixture.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdFixture_CellDoubleClick);
            this.GrdFixture.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdFixture_CellEnter);
            this.GrdFixture.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdFixture_CellLeave);
            this.GrdFixture.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdFixture_RowsAdded);
            this.GrdFixture.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdFixture_KeyDown);
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Item Code";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column1.Width = 200;
            // 
            // Column2
            // 
            dataGridViewCellStyle2.BackColor = System.Drawing.Color.LightGray;
            this.Column2.DefaultCellStyle = dataGridViewCellStyle2;
            this.Column2.HeaderText = "Item Name";
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            this.Column2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column2.Width = 350;
            // 
            // CustomerPartNo
            // 
            this.CustomerPartNo.HeaderText = "Customer Part No";
            this.CustomerPartNo.Name = "CustomerPartNo";
            this.CustomerPartNo.ReadOnly = true;
            this.CustomerPartNo.Width = 200;
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(86, 119);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(105, 15);
            this.LblHelp1.TabIndex = 101;
            this.LblHelp1.Text = "Press F1 For Help";
            this.LblHelp1.Visible = false;
            // 
            // LblInsRow
            // 
            this.LblInsRow.AutoSize = true;
            this.LblInsRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsRow.Location = new System.Drawing.Point(262, 119);
            this.LblInsRow.Name = "LblInsRow";
            this.LblInsRow.Size = new System.Drawing.Size(133, 15);
            this.LblInsRow.TabIndex = 102;
            this.LblInsRow.Text = "Press F3 To Insert Row";
            this.LblInsRow.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(227, 64);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 400;
            this.label1.Text = "*";
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(454, 119);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(139, 15);
            this.LblDelRow.TabIndex = 103;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            this.LblDelRow.Visible = false;
            // 
            // CmbType
            // 
            this.CmbType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Jig",
            "Fix"});
            this.CmbType.Location = new System.Drawing.Point(114, 7);
            this.CmbType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(110, 23);
            this.CmbType.TabIndex = 0;
            this.CmbType.Tag = "S Type";
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            this.CmbType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbType_KeyDown);
            this.CmbType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbType_KeyPress);
            // 
            // LblType
            // 
            this.LblType.AutoSize = true;
            this.LblType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblType.Location = new System.Drawing.Point(73, 11);
            this.LblType.Name = "LblType";
            this.LblType.Size = new System.Drawing.Size(39, 15);
            this.LblType.TabIndex = 393;
            this.LblType.Text = "Type :";
            // 
            // LblFixCode
            // 
            this.LblFixCode.AutoSize = true;
            this.LblFixCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFixCode.Location = new System.Drawing.Point(29, 39);
            this.LblFixCode.Name = "LblFixCode";
            this.LblFixCode.Size = new System.Drawing.Size(83, 15);
            this.LblFixCode.TabIndex = 394;
            this.LblFixCode.Text = "Jig/Fix. Code :";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(608, 11);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(12, 15);
            this.LblS3.TabIndex = 404;
            this.LblS3.Text = "*";
            // 
            // LblRate
            // 
            this.LblRate.AutoSize = true;
            this.LblRate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRate.Location = new System.Drawing.Point(76, 65);
            this.LblRate.Name = "LblRate";
            this.LblRate.Size = new System.Drawing.Size(36, 15);
            this.LblRate.TabIndex = 395;
            this.LblRate.Text = "Rate:";
            // 
            // LblLife
            // 
            this.LblLife.AutoSize = true;
            this.LblLife.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLife.Location = new System.Drawing.Point(78, 91);
            this.LblLife.Name = "LblLife";
            this.LblLife.Size = new System.Drawing.Size(33, 15);
            this.LblLife.TabIndex = 396;
            this.LblLife.Text = "Life :";
            // 
            // TxtMake
            // 
            this.TxtMake.BackColor = System.Drawing.SystemColors.Window;
            this.TxtMake.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMake.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMake.Location = new System.Drawing.Point(430, 60);
            this.TxtMake.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtMake.MaxLength = 100;
            this.TxtMake.Name = "TxtMake";
            this.TxtMake.Size = new System.Drawing.Size(175, 21);
            this.TxtMake.TabIndex = 4;
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(506, 34);
            this.DTP1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 388;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(227, 39);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 398;
            this.LblS2.Text = "*";
            // 
            // LblPurDate
            // 
            this.LblPurDate.AutoSize = true;
            this.LblPurDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPurDate.Location = new System.Drawing.Point(320, 39);
            this.LblPurDate.Name = "LblPurDate";
            this.LblPurDate.Size = new System.Drawing.Size(107, 15);
            this.LblPurDate.TabIndex = 402;
            this.LblPurDate.Text = "Date of Purchase :";
            // 
            // TxtRate
            // 
            this.TxtRate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtRate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRate.Location = new System.Drawing.Point(114, 60);
            this.TxtRate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtRate.MaxLength = 11;
            this.TxtRate.Name = "TxtRate";
            this.TxtRate.Size = new System.Drawing.Size(110, 21);
            this.TxtRate.TabIndex = 3;
            this.TxtRate.Tag = "N Rate";
            this.TxtRate.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtRate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtRate_KeyPress);
            // 
            // LblMake
            // 
            this.LblMake.AutoSize = true;
            this.LblMake.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMake.Location = new System.Drawing.Point(383, 64);
            this.LblMake.Name = "LblMake";
            this.LblMake.Size = new System.Drawing.Size(44, 15);
            this.LblMake.TabIndex = 403;
            this.LblMake.Text = "Make :";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(226, 12);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 397;
            this.LblS1.Text = "*";
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(529, 38);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(69, 15);
            this.LblDate.TabIndex = 405;
            this.LblDate.Text = "dd/mm/yyyy";
            this.LblDate.Visible = false;
            // 
            // TxtLife
            // 
            this.TxtLife.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLife.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLife.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLife.Location = new System.Drawing.Point(114, 86);
            this.TxtLife.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtLife.MaxLength = 4;
            this.TxtLife.Name = "TxtLife";
            this.TxtLife.Size = new System.Drawing.Size(42, 21);
            this.TxtLife.TabIndex = 5;
            this.TxtLife.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLife_KeyPress);
            // 
            // LblFixName
            // 
            this.LblFixName.AutoSize = true;
            this.LblFixName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFixName.Location = new System.Drawing.Point(341, 11);
            this.LblFixName.Name = "LblFixName";
            this.LblFixName.Size = new System.Drawing.Size(88, 15);
            this.LblFixName.TabIndex = 401;
            this.LblFixName.Text = "Jig/Fix. Name :";
            // 
            // CmbLifeType
            // 
            this.CmbLifeType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbLifeType.FormattingEnabled = true;
            this.CmbLifeType.Items.AddRange(new object[] {
            "Days",
            "Months",
            "Years"});
            this.CmbLifeType.Location = new System.Drawing.Point(158, 86);
            this.CmbLifeType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbLifeType.Name = "CmbLifeType";
            this.CmbLifeType.Size = new System.Drawing.Size(66, 23);
            this.CmbLifeType.TabIndex = 6;
            this.CmbLifeType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbLifeType_KeyDown);
            this.CmbLifeType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbLifeType_KeyPress);
            // 
            // TxtJigFixName
            // 
            this.TxtJigFixName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtJigFixName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtJigFixName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtJigFixName.Location = new System.Drawing.Point(430, 7);
            this.TxtJigFixName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtJigFixName.MaxLength = 150;
            this.TxtJigFixName.Name = "TxtJigFixName";
            this.TxtJigFixName.Size = new System.Drawing.Size(175, 21);
            this.TxtJigFixName.TabIndex = 1;
            this.TxtJigFixName.Tag = "S Jig/Fix. Name";
            // 
            // TxtPurDate
            // 
            this.TxtPurDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPurDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPurDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPurDate.Location = new System.Drawing.Point(430, 34);
            this.TxtPurDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtPurDate.Name = "TxtPurDate";
            this.TxtPurDate.Size = new System.Drawing.Size(76, 21);
            this.TxtPurDate.TabIndex = 2;
            this.TxtPurDate.Enter += new System.EventHandler(this.TxtPurDate_Enter);
            this.TxtPurDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPurDate_KeyPress);
            this.TxtPurDate.Leave += new System.EventHandler(this.TxtPurDate_Leave);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.groupBox6);
            this.Edit.Controls.Add(this.GrdOperation);
            this.Edit.Controls.Add(this.lblEdit);
            this.Edit.Controls.Add(this.LblSUOMCode);
            this.Edit.Controls.Add(this.TxtSJigCode);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(835, 382);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // groupBox6
            // 
            this.groupBox6.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.groupBox6.Controls.Add(this.CmbPageSize);
            this.groupBox6.Controls.Add(this.Page);
            this.groupBox6.Controls.Add(this.label22);
            this.groupBox6.Controls.Add(this.BtnPrevious);
            this.groupBox6.Controls.Add(this.BtnFirst);
            this.groupBox6.Controls.Add(this.BtnNext);
            this.groupBox6.Controls.Add(this.BtnLast);
            this.groupBox6.Controls.Add(this.BtnGo);
            this.groupBox6.Controls.Add(this.TxtPageNo);
            this.groupBox6.Controls.Add(this.lblPageDesc);
            this.groupBox6.Location = new System.Drawing.Point(80, 320);
            this.groupBox6.Name = "groupBox6";
            this.groupBox6.Size = new System.Drawing.Size(635, 51);
            this.groupBox6.TabIndex = 6752;
            this.groupBox6.TabStop = false;
            // 
            // CmbPageSize
            // 
            this.CmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPageSize.FormattingEnabled = true;
            this.CmbPageSize.Items.AddRange(new object[] {
            "10",
            "25",
            "50",
            "100"});
            this.CmbPageSize.Location = new System.Drawing.Point(569, 20);
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.Size = new System.Drawing.Size(51, 23);
            this.CmbPageSize.TabIndex = 6752;
            this.CmbPageSize.SelectedIndexChanged += new System.EventHandler(this.CmbPageSize_SelectedIndexChanged);
            // 
            // Page
            // 
            this.Page.AutoSize = true;
            this.Page.Location = new System.Drawing.Point(154, 21);
            this.Page.Name = "Page";
            this.Page.Size = new System.Drawing.Size(10, 15);
            this.Page.TabIndex = 17;
            this.Page.Text = "l";
            // 
            // label22
            // 
            this.label22.AutoSize = true;
            this.label22.Location = new System.Drawing.Point(494, 24);
            this.label22.Name = "label22";
            this.label22.Size = new System.Drawing.Size(69, 15);
            this.label22.TabIndex = 6753;
            this.label22.Text = "Page Size :";
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.Location = new System.Drawing.Point(9, 21);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(25, 21);
            this.BtnPrevious.TabIndex = 9;
            this.BtnPrevious.Text = "<<";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // BtnFirst
            // 
            this.BtnFirst.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnFirst.Location = new System.Drawing.Point(40, 20);
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.Size = new System.Drawing.Size(25, 21);
            this.BtnFirst.TabIndex = 10;
            this.BtnFirst.Text = "<";
            this.BtnFirst.UseVisualStyleBackColor = true;
            this.BtnFirst.Click += new System.EventHandler(this.BtnFirst_Click);
            // 
            // BtnNext
            // 
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.Location = new System.Drawing.Point(71, 21);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(25, 21);
            this.BtnNext.TabIndex = 11;
            this.BtnNext.Text = ">";
            this.BtnNext.UseVisualStyleBackColor = true;
            this.BtnNext.Click += new System.EventHandler(this.BtnNext_Click);
            // 
            // BtnLast
            // 
            this.BtnLast.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLast.Location = new System.Drawing.Point(102, 21);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(25, 21);
            this.BtnLast.TabIndex = 12;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnGo
            // 
            this.BtnGo.Location = new System.Drawing.Point(243, 21);
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.Size = new System.Drawing.Size(37, 21);
            this.BtnGo.TabIndex = 14;
            this.BtnGo.Text = "Go";
            this.BtnGo.UseVisualStyleBackColor = true;
            this.BtnGo.Click += new System.EventHandler(this.BtnGo_Click);
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPageNo.Location = new System.Drawing.Point(133, 21);
            this.TxtPageNo.MaxLength = 4;
            this.TxtPageNo.Name = "TxtPageNo";
            this.TxtPageNo.Size = new System.Drawing.Size(31, 21);
            this.TxtPageNo.TabIndex = 13;
            this.TxtPageNo.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            this.TxtPageNo.TextChanged += new System.EventHandler(this.TxtPageNo_TextChanged);
            this.TxtPageNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPageNo_KeyPress);
            this.TxtPageNo.Validated += new System.EventHandler(this.TxtPageNo_Validated);
            // 
            // lblPageDesc
            // 
            this.lblPageDesc.AutoSize = true;
            this.lblPageDesc.Location = new System.Drawing.Point(153, 6);
            this.lblPageDesc.Name = "lblPageDesc";
            this.lblPageDesc.Size = new System.Drawing.Size(0, 15);
            this.lblPageDesc.TabIndex = 14;
            // 
            // GrdOperation
            // 
            this.GrdOperation.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdOperation.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdOperation.AutoGenerateColumns = false;
            this.GrdOperation.ColumnInfo = resources.GetString("GrdOperation.ColumnInfo");
            this.GrdOperation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdOperation.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdOperation.Location = new System.Drawing.Point(120, 45);
            this.GrdOperation.Name = "GrdOperation";
            this.GrdOperation.Rows.Count = 2;
            this.GrdOperation.Rows.DefaultSize = 20;
            this.GrdOperation.ShowCursor = true;
            this.GrdOperation.Size = new System.Drawing.Size(495, 269);
            this.GrdOperation.StyleInfo = resources.GetString("GrdOperation.StyleInfo");
            this.GrdOperation.TabIndex = 385;
            this.GrdOperation.TabStop = false;
            this.GrdOperation.Click += new System.EventHandler(this.GrdOperation_Click);
            // 
            // lblEdit
            // 
            this.lblEdit.AutoSize = true;
            this.lblEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.lblEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblEdit.ForeColor = System.Drawing.Color.Blue;
            this.lblEdit.Location = new System.Drawing.Point(265, 19);
            this.lblEdit.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblEdit.Name = "lblEdit";
            this.lblEdit.Size = new System.Drawing.Size(105, 15);
            this.lblEdit.TabIndex = 384;
            this.lblEdit.Text = "Press F1 For Help";
            this.lblEdit.Visible = false;
            // 
            // LblSUOMCode
            // 
            this.LblSUOMCode.AutoSize = true;
            this.LblSUOMCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSUOMCode.Location = new System.Drawing.Point(66, 19);
            this.LblSUOMCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSUOMCode.Name = "LblSUOMCode";
            this.LblSUOMCode.Size = new System.Drawing.Size(83, 15);
            this.LblSUOMCode.TabIndex = 383;
            this.LblSUOMCode.Text = "Jig/Fix. Code :";
            // 
            // TxtSJigCode
            // 
            this.TxtSJigCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSJigCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSJigCode.Location = new System.Drawing.Point(151, 16);
            this.TxtSJigCode.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.TxtSJigCode.Name = "TxtSJigCode";
            this.TxtSJigCode.Size = new System.Drawing.Size(110, 21);
            this.TxtSJigCode.TabIndex = 0;
            this.TxtSJigCode.Tag = "";
            this.TxtSJigCode.TextChanged += new System.EventHandler(this.TxtSJigCode_TextChanged);
            this.TxtSJigCode.DoubleClick += new System.EventHandler(this.TxtSJigCode_DoubleClick);
            this.TxtSJigCode.Enter += new System.EventHandler(this.TxtSJigCode_Enter);
            this.TxtSJigCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSJigCode_KeyDown);
            this.TxtSJigCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSJigCode_KeyPress);
            this.TxtSJigCode.Leave += new System.EventHandler(this.TxtSJigCode_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(494, 10);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(90, 32);
            this.BtnShowAll.TabIndex = 1;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmFixture
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(843, 404);
            this.Controls.Add(this.TbFixture);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.Black;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmFixture";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Tag = "Jig/Fixture";
            this.Text = "Jig/Fixture";
            this.TransparencyKey = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmFixture_FormClosing);
            this.Load += new System.EventHandler(this.FrmFixture_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmFixture_KeyPress);
            this.TbFixture.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdFixture)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            this.groupBox6.ResumeLayout(false);
            this.groupBox6.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOperation)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbFixture;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label lblmantory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label lblEdit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TextBox TxtSJigCode;
        private System.Windows.Forms.Label LblSUOMCode;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label LblType;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblFixCode;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.Label LblRate;
        private System.Windows.Forms.TextBox TxtPurDate;
        private System.Windows.Forms.Label LblLife;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.TextBox TxtRate;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TextBox TxtLife;
        private System.Windows.Forms.TextBox TxtMake;
        private System.Windows.Forms.ComboBox CmbLifeType;
        private System.Windows.Forms.TextBox TxtJigFixName;
        private System.Windows.Forms.Label LblFixName;
        private System.Windows.Forms.Label LblMake;
        private System.Windows.Forms.Label LblPurDate;
        private System.Windows.Forms.Label LblInsRow;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblDelRow;
        private DataGridViewEx GrdFixture;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn CustomerPartNo;
        private System.Windows.Forms.TextBox TxtFix;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdOperation;
        private System.Windows.Forms.GroupBox groupBox6;
        private System.Windows.Forms.ComboBox CmbPageSize;
        private System.Windows.Forms.Label Page;
        private System.Windows.Forms.Label label22;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnGo;
        private System.Windows.Forms.TextBox TxtPageNo;
        private System.Windows.Forms.Label lblPageDesc;

    }
}