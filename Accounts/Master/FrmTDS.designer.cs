namespace SWOT_MFG
{
    partial class FrmTDS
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
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTDS));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TpCash = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblEffective = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.TxtEffectiveDate = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.lblhp = new System.Windows.Forms.Label();
            this.TxtTDSName = new System.Windows.Forms.TextBox();
            this.LblTDSName = new System.Windows.Forms.Label();
            this.TxtTDSCode = new System.Windows.Forms.TextBox();
            this.LblGrdF1Help = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.LblDeleteF2 = new System.Windows.Forms.Label();
            this.LblRowInsert = new System.Windows.Forms.Label();
            this.GrdTDS = new SWOT_MFG.DataGridViewEx();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.CurrencyCode = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.CurrencyType = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Column1 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.LblTDSCode = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblSTDSCode = new System.Windows.Forms.Label();
            this.LblEditF1 = new System.Windows.Forms.Label();
            this.TxtSTDSCode = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdSTDS = new SWOT_MFG.DataGridViewEx();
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
            ((System.ComponentModel.ISupportInitialize)(this.GrdTDS)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSTDS)).BeginInit();
            this.SuspendLayout();
            // 
            // TpCash
            // 
            this.TpCash.Controls.Add(this.Add);
            this.TpCash.Controls.Add(this.Edit);
            this.TpCash.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TpCash.Location = new System.Drawing.Point(-4, -3);
            this.TpCash.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TpCash.Name = "TpCash";
            this.TpCash.SelectedIndex = 0;
            this.TpCash.Size = new System.Drawing.Size(693, 416);
            this.TpCash.TabIndex = 0;
            this.TpCash.SelectedIndexChanged += new System.EventHandler(this.TpCash_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.LblEffective);
            this.Add.Controls.Add(this.DTP2);
            this.Add.Controls.Add(this.TxtEffectiveDate);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.lblhp);
            this.Add.Controls.Add(this.TxtTDSName);
            this.Add.Controls.Add(this.LblTDSName);
            this.Add.Controls.Add(this.TxtTDSCode);
            this.Add.Controls.Add(this.LblGrdF1Help);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.LblDeleteF2);
            this.Add.Controls.Add(this.LblRowInsert);
            this.Add.Controls.Add(this.GrdTDS);
            this.Add.Controls.Add(this.LblTDSCode);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(685, 388);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // LblEffective
            // 
            this.LblEffective.AutoSize = true;
            this.LblEffective.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEffective.Location = new System.Drawing.Point(24, 39);
            this.LblEffective.Name = "LblEffective";
            this.LblEffective.Size = new System.Drawing.Size(90, 15);
            this.LblEffective.TabIndex = 87;
            this.LblEffective.Text = "Effective From :";
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(197, 36);
            this.DTP2.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(17, 21);
            this.DTP2.TabIndex = 86;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // TxtEffectiveDate
            // 
            this.TxtEffectiveDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEffectiveDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEffectiveDate.Location = new System.Drawing.Point(117, 36);
            this.TxtEffectiveDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtEffectiveDate.MaxLength = 75;
            this.TxtEffectiveDate.Name = "TxtEffectiveDate";
            this.TxtEffectiveDate.Size = new System.Drawing.Size(96, 21);
            this.TxtEffectiveDate.TabIndex = 85;
            this.TxtEffectiveDate.Tag = "";
            this.TxtEffectiveDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEffectiveDate_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(656, 13);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 84;
            this.label3.Text = "*";
            // 
            // lblhp
            // 
            this.lblhp.AutoSize = true;
            this.lblhp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhp.ForeColor = System.Drawing.Color.Blue;
            this.lblhp.Location = new System.Drawing.Point(235, 13);
            this.lblhp.Name = "lblhp";
            this.lblhp.Size = new System.Drawing.Size(105, 15);
            this.lblhp.TabIndex = 83;
            this.lblhp.Text = "Press F1 For Help";
            this.lblhp.Visible = false;
            // 
            // TxtTDSName
            // 
            this.TxtTDSName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTDSName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTDSName.Location = new System.Drawing.Point(496, 10);
            this.TxtTDSName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTDSName.MaxLength = 100;
            this.TxtTDSName.Name = "TxtTDSName";
            this.TxtTDSName.Size = new System.Drawing.Size(157, 21);
            this.TxtTDSName.TabIndex = 3;
            this.TxtTDSName.Tag = "S TDS Type Name";
            this.TxtTDSName.Validated += new System.EventHandler(this.TxtTDSName_Validated);
            // 
            // LblTDSName
            // 
            this.LblTDSName.AutoSize = true;
            this.LblTDSName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTDSName.Location = new System.Drawing.Point(390, 13);
            this.LblTDSName.Name = "LblTDSName";
            this.LblTDSName.Size = new System.Drawing.Size(103, 15);
            this.LblTDSName.TabIndex = 82;
            this.LblTDSName.Text = "TDS Type Name :";
            // 
            // TxtTDSCode
            // 
            this.TxtTDSCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTDSCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTDSCode.Location = new System.Drawing.Point(117, 10);
            this.TxtTDSCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTDSCode.MaxLength = 100;
            this.TxtTDSCode.Name = "TxtTDSCode";
            this.TxtTDSCode.Size = new System.Drawing.Size(96, 21);
            this.TxtTDSCode.TabIndex = 2;
            this.TxtTDSCode.Tag = "S CategoryName";
            this.TxtTDSCode.DoubleClick += new System.EventHandler(this.TxtTDSCode_DoubleClick);
            this.TxtTDSCode.Enter += new System.EventHandler(this.TxtTDSCode_Enter);
            this.TxtTDSCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtTDSCode_KeyDown);
            this.TxtTDSCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCategory_KeyPress);
            this.TxtTDSCode.Leave += new System.EventHandler(this.TxtTDSCode_Leave);
            this.TxtTDSCode.Validated += new System.EventHandler(this.TxtCategory_Validated);
            // 
            // LblGrdF1Help
            // 
            this.LblGrdF1Help.AutoSize = true;
            this.LblGrdF1Help.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGrdF1Help.ForeColor = System.Drawing.Color.Blue;
            this.LblGrdF1Help.Location = new System.Drawing.Point(70, 69);
            this.LblGrdF1Help.Name = "LblGrdF1Help";
            this.LblGrdF1Help.Size = new System.Drawing.Size(105, 15);
            this.LblGrdF1Help.TabIndex = 80;
            this.LblGrdF1Help.Text = "Press F1 For Help";
            this.LblGrdF1Help.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(216, 13);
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
            this.LblDeleteF2.Location = new System.Drawing.Point(540, 69);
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
            this.LblRowInsert.Location = new System.Drawing.Point(304, 69);
            this.LblRowInsert.Name = "LblRowInsert";
            this.LblRowInsert.Size = new System.Drawing.Size(133, 15);
            this.LblRowInsert.TabIndex = 75;
            this.LblRowInsert.Text = "Press F3 To Insert Row";
            this.LblRowInsert.Visible = false;
            // 
            // GrdTDS
            // 
            this.GrdTDS.BackgroundColor = System.Drawing.Color.White;
            this.GrdTDS.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdTDS.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdTDS.ColumnHeadersHeight = 40;
            this.GrdTDS.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdTDS.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column2,
            this.Column3,
            this.CurrencyCode,
            this.CurrencyType,
            this.Column1});
            this.GrdTDS.GridColor = System.Drawing.Color.Black;
            this.GrdTDS.Location = new System.Drawing.Point(6, 86);
            this.GrdTDS.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdTDS.Name = "GrdTDS";
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdTDS.RowHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdTDS.RowHeadersWidth = 70;
            this.GrdTDS.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdTDS.Size = new System.Drawing.Size(673, 241);
            this.GrdTDS.TabIndex = 4;
            this.GrdTDS.Tag = "SSSO";
            this.GrdTDS.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTDS_CellDoubleClick);
            this.GrdTDS.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTDS_CellEnter);
            this.GrdTDS.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTDS_CellLeave);
            this.GrdTDS.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdTDS_RowsAdded);
            this.GrdTDS.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdTDS_RowsRemoved);
            this.GrdTDS.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdTDS_KeyDown);
            this.GrdTDS.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdTDS_KeyPress);
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Account ";
            this.Column2.Name = "Column2";
            this.Column2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Account Name";
            this.Column3.Name = "Column3";
            this.Column3.Width = 250;
            // 
            // CurrencyCode
            // 
            this.CurrencyCode.DecimalLength = 2;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F2";
            this.CurrencyCode.DefaultCellStyle = dataGridViewCellStyle2;
            this.CurrencyCode.HeaderText = "Company%";
            this.CurrencyCode.Name = "CurrencyCode";
            this.CurrencyCode.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.CurrencyCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.CurrencyCode.Width = 75;
            // 
            // CurrencyType
            // 
            this.CurrencyType.DecimalLength = 2;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F2";
            this.CurrencyType.DefaultCellStyle = dataGridViewCellStyle3;
            this.CurrencyType.HeaderText = "Firm%";
            this.CurrencyType.Name = "CurrencyType";
            this.CurrencyType.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.CurrencyType.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.CurrencyType.Width = 75;
            // 
            // Column1
            // 
            this.Column1.DecimalLength = 2;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle4.Format = "F2";
            this.Column1.DefaultCellStyle = dataGridViewCellStyle4;
            this.Column1.HeaderText = "Individual%";
            this.Column1.Name = "Column1";
            this.Column1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column1.Width = 75;
            // 
            // LblTDSCode
            // 
            this.LblTDSCode.AutoSize = true;
            this.LblTDSCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTDSCode.Location = new System.Drawing.Point(16, 13);
            this.LblTDSCode.Name = "LblTDSCode";
            this.LblTDSCode.Size = new System.Drawing.Size(98, 15);
            this.LblTDSCode.TabIndex = 48;
            this.LblTDSCode.Text = "TDS Type Code :";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(570, 362);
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
            this.BtnSubmit.Location = new System.Drawing.Point(242, 343);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 0;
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
            this.BtnCancel.Location = new System.Drawing.Point(342, 343);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 1;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.LblSTDSCode);
            this.Edit.Controls.Add(this.LblEditF1);
            this.Edit.Controls.Add(this.TxtSTDSCode);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.GrdSTDS);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(685, 388);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // LblSTDSCode
            // 
            this.LblSTDSCode.AutoSize = true;
            this.LblSTDSCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSTDSCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSTDSCode.Location = new System.Drawing.Point(44, 15);
            this.LblSTDSCode.Name = "LblSTDSCode";
            this.LblSTDSCode.Size = new System.Drawing.Size(101, 15);
            this.LblSTDSCode.TabIndex = 56;
            this.LblSTDSCode.Text = "TDS Type Code  :";
            // 
            // LblEditF1
            // 
            this.LblEditF1.AutoSize = true;
            this.LblEditF1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEditF1.ForeColor = System.Drawing.Color.Blue;
            this.LblEditF1.Location = new System.Drawing.Point(308, 15);
            this.LblEditF1.Name = "LblEditF1";
            this.LblEditF1.Size = new System.Drawing.Size(105, 15);
            this.LblEditF1.TabIndex = 55;
            this.LblEditF1.Text = "Press F1 For Help";
            this.LblEditF1.Visible = false;
            // 
            // TxtSTDSCode
            // 
            this.TxtSTDSCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSTDSCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSTDSCode.Location = new System.Drawing.Point(148, 14);
            this.TxtSTDSCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSTDSCode.MaxLength = 100;
            this.TxtSTDSCode.Name = "TxtSTDSCode";
            this.TxtSTDSCode.ReadOnly = true;
            this.TxtSTDSCode.Size = new System.Drawing.Size(155, 21);
            this.TxtSTDSCode.TabIndex = 53;
            this.TxtSTDSCode.Tag = "";
            this.TxtSTDSCode.TextChanged += new System.EventHandler(this.TxtSTDSCode_TextChanged);
            this.TxtSTDSCode.DoubleClick += new System.EventHandler(this.TxtSTDSCode_DoubleClick);
            this.TxtSTDSCode.Enter += new System.EventHandler(this.TxtSTDSCode_Enter);
            this.TxtSTDSCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSTDSCode_KeyDown);
            this.TxtSTDSCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSTDSCode_KeyPress);
            this.TxtSTDSCode.Leave += new System.EventHandler(this.TxtSTDSCode_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(541, 7);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 3;
            this.BtnShowAll.Text = "Sho&w All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdSTDS
            // 
            this.GrdSTDS.BackgroundColor = System.Drawing.Color.White;
            this.GrdSTDS.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle6.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle6.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle6.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle6.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle6.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSTDS.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle6;
            this.GrdSTDS.ColumnHeadersHeight = 40;
            this.GrdSTDS.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSTDS.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column6,
            this.Column7,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSTDS.GridColor = System.Drawing.Color.Black;
            this.GrdSTDS.Location = new System.Drawing.Point(29, 47);
            this.GrdSTDS.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdSTDS.Name = "GrdSTDS";
            this.GrdSTDS.RowHeadersWidth = 70;
            this.GrdSTDS.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSTDS.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSTDS.Size = new System.Drawing.Size(612, 326);
            this.GrdSTDS.TabIndex = 0;
            this.GrdSTDS.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSTDS_CellContentClick);
            this.GrdSTDS.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSCashBank_RowsAdded);
            this.GrdSTDS.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSCashBank_RowsRemoved);
            // 
            // Column6
            // 
            this.Column6.DataPropertyName = "TDSTypeCode";
            this.Column6.HeaderText = "TDS Type Code";
            this.Column6.Name = "Column6";
            this.Column6.ReadOnly = true;
            this.Column6.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column6.Width = 180;
            // 
            // Column7
            // 
            this.Column7.DataPropertyName = "TDSTypeName";
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle7.Format = "F2";
            this.Column7.DefaultCellStyle = dataGridViewCellStyle7;
            this.Column7.HeaderText = "TDS Type Name";
            this.Column7.Name = "Column7";
            this.Column7.ReadOnly = true;
            this.Column7.Resizable = System.Windows.Forms.DataGridViewTriState.True;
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
            // FrmTDS
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(690, 410);
            this.Controls.Add(this.TpCash);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTDS";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "TDS ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCashBank_FormClosing);
            this.Load += new System.EventHandler(this.FrmCashBank_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmCashBank_KeyPress);
            this.TpCash.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTDS)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSTDS)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TpCash;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private DataGridViewEx GrdSTDS;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveRquestNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveRquestDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveType;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveFrom;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveTo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label LblTDSCode;
        private System.Windows.Forms.TextBox TxtSTDSCode;
        private System.Windows.Forms.Label LblSTDSCode;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label LblDeleteF2;
        private System.Windows.Forms.Label LblRowInsert;
        private DataGridViewEx GrdTDS;
        private System.Windows.Forms.Label LblGrdF1Help;
        private System.Windows.Forms.Label LblEditF1;
        private System.Windows.Forms.TextBox TxtTDSName;
        private System.Windows.Forms.Label LblTDSName;
        private System.Windows.Forms.TextBox TxtTDSCode;
        private System.Windows.Forms.Label lblhp;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label LblEffective;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.TextBox TxtEffectiveDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column3;
        private TNumEditDataGridViewColumn CurrencyCode;
        private TNumEditDataGridViewColumn CurrencyType;
        private TNumEditDataGridViewColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column6;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column7;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}