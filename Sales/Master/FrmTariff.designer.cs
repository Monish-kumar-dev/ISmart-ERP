namespace SWOT_MFG
{
    partial class FrmTariff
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTariff));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.tabAdd = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.label2 = new System.Windows.Forms.Label();
            this.BtnCancel1 = new System.Windows.Forms.Button();
            this.BtnSubmit1 = new System.Windows.Forms.Button();
            this.GrdHsn = new System.Windows.Forms.DataGridView();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.lbls1 = new System.Windows.Forms.Label();
            this.LblTariffDescription = new System.Windows.Forms.Label();
            this.TxtTariffName = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtTariffCode = new System.Windows.Forms.TextBox();
            this.LblTariffNo = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.TxtSTriffNo = new System.Windows.Forms.TextBox();
            this.LblSTariffNo = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.lblhelp = new System.Windows.Forms.Label();
            this.GrdTariff = new System.Windows.Forms.DataGridView();
            this.dataGridViewTextBoxColumn9 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn10 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.tabAdd.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdHsn)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTariff)).BeginInit();
            this.SuspendLayout();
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
            // tabAdd
            // 
            this.tabAdd.Controls.Add(this.Add);
            this.tabAdd.Controls.Add(this.Edit);
            this.tabAdd.Location = new System.Drawing.Point(5, 2);
            this.tabAdd.Name = "tabAdd";
            this.tabAdd.SelectedIndex = 0;
            this.tabAdd.Size = new System.Drawing.Size(605, 387);
            this.tabAdd.TabIndex = 3;
            this.tabAdd.SelectedIndexChanged += new System.EventHandler(this.Edit1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.BtnCancel1);
            this.Add.Controls.Add(this.BtnSubmit1);
            this.Add.Controls.Add(this.GrdHsn);
            this.Add.Controls.Add(this.lbls1);
            this.Add.Controls.Add(this.LblTariffDescription);
            this.Add.Controls.Add(this.TxtTariffName);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtTariffCode);
            this.Add.Controls.Add(this.LblTariffNo);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(597, 359);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(426, 52);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(110, 15);
            this.label2.TabIndex = 20;
            this.label2.Text = "*Mandatory Fields";
            // 
            // BtnCancel1
            // 
            this.BtnCancel1.BackColor = System.Drawing.Color.White;
            this.BtnCancel1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel1.BackgroundImage")));
            this.BtnCancel1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel1.ForeColor = System.Drawing.Color.White;
            this.BtnCancel1.Location = new System.Drawing.Point(287, 316);
            this.BtnCancel1.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel1.Name = "BtnCancel1";
            this.BtnCancel1.Size = new System.Drawing.Size(90, 32);
            this.BtnCancel1.TabIndex = 19;
            this.BtnCancel1.Text = "&Cancel";
            this.BtnCancel1.UseVisualStyleBackColor = false;
            this.BtnCancel1.Click += new System.EventHandler(this.BtnCancel1_Click);
            // 
            // BtnSubmit1
            // 
            this.BtnSubmit1.BackColor = System.Drawing.Color.White;
            this.BtnSubmit1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit1.BackgroundImage")));
            this.BtnSubmit1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit1.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit1.Location = new System.Drawing.Point(189, 316);
            this.BtnSubmit1.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit1.Name = "BtnSubmit1";
            this.BtnSubmit1.Size = new System.Drawing.Size(90, 32);
            this.BtnSubmit1.TabIndex = 18;
            this.BtnSubmit1.Text = "&Submit";
            this.BtnSubmit1.UseVisualStyleBackColor = false;
            this.BtnSubmit1.Click += new System.EventHandler(this.BtnSubmit1_Click);
            // 
            // GrdHsn
            // 
            this.GrdHsn.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdHsn.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdHsn.ColumnHeadersHeight = 40;
            this.GrdHsn.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdHsn.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn3,
            this.dataGridViewTextBoxColumn4});
            this.GrdHsn.GridColor = System.Drawing.Color.Black;
            this.GrdHsn.Location = new System.Drawing.Point(10, 73);
            this.GrdHsn.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.GrdHsn.Name = "GrdHsn";
            this.GrdHsn.ReadOnly = true;
            this.GrdHsn.RowHeadersWidth = 70;
            this.GrdHsn.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdHsn.Size = new System.Drawing.Size(573, 237);
            this.GrdHsn.TabIndex = 17;
            this.GrdHsn.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdHsn_CellDoubleClick);
            this.GrdHsn.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdHsn_KeyDown);
            this.GrdHsn.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdHsn_KeyPress);
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "Tax  Code";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            this.dataGridViewTextBoxColumn3.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn3.Width = 150;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Tax Percentage";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            this.dataGridViewTextBoxColumn4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn4.Width = 200;
            // 
            // lbls1
            // 
            this.lbls1.AutoSize = true;
            this.lbls1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls1.ForeColor = System.Drawing.Color.Blue;
            this.lbls1.Location = new System.Drawing.Point(539, 21);
            this.lbls1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lbls1.Name = "lbls1";
            this.lbls1.Size = new System.Drawing.Size(15, 18);
            this.lbls1.TabIndex = 16;
            this.lbls1.Text = "*";
            // 
            // LblTariffDescription
            // 
            this.LblTariffDescription.AutoSize = true;
            this.LblTariffDescription.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblTariffDescription.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblTariffDescription.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTariffDescription.ForeColor = System.Drawing.Color.Black;
            this.LblTariffDescription.Location = new System.Drawing.Point(289, 21);
            this.LblTariffDescription.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTariffDescription.Name = "LblTariffDescription";
            this.LblTariffDescription.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblTariffDescription.Size = new System.Drawing.Size(126, 15);
            this.LblTariffDescription.TabIndex = 15;
            this.LblTariffDescription.Text = "HSN/SAC Description :";
            // 
            // TxtTariffName
            // 
            this.TxtTariffName.AcceptsReturn = true;
            this.TxtTariffName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTariffName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTariffName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtTariffName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTariffName.ForeColor = System.Drawing.Color.Black;
            this.TxtTariffName.Location = new System.Drawing.Point(417, 21);
            this.TxtTariffName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTariffName.MaxLength = 100;
            this.TxtTariffName.Name = "TxtTariffName";
            this.TxtTariffName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtTariffName.Size = new System.Drawing.Size(119, 23);
            this.TxtTariffName.TabIndex = 14;
            this.TxtTariffName.Tag = "S HSN Description";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(244, 21);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(15, 18);
            this.label1.TabIndex = 13;
            this.label1.Text = "*";
            // 
            // TxtTariffCode
            // 
            this.TxtTariffCode.AcceptsReturn = true;
            this.TxtTariffCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTariffCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTariffCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtTariffCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTariffCode.ForeColor = System.Drawing.Color.Black;
            this.TxtTariffCode.Location = new System.Drawing.Point(104, 21);
            this.TxtTariffCode.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTariffCode.MaxLength = 50;
            this.TxtTariffCode.Name = "TxtTariffCode";
            this.TxtTariffCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtTariffCode.Size = new System.Drawing.Size(137, 23);
            this.TxtTariffCode.TabIndex = 11;
            this.TxtTariffCode.Tag = "S HSN No";
            // 
            // LblTariffNo
            // 
            this.LblTariffNo.AutoSize = true;
            this.LblTariffNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblTariffNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblTariffNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTariffNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTariffNo.Location = new System.Drawing.Point(27, 21);
            this.LblTariffNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTariffNo.Name = "LblTariffNo";
            this.LblTariffNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblTariffNo.Size = new System.Drawing.Size(75, 15);
            this.LblTariffNo.TabIndex = 12;
            this.LblTariffNo.Text = "HSN/SAC No:";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(446, 430);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 5;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(725, 447);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(346, 430);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 4;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.TxtSTriffNo);
            this.Edit.Controls.Add(this.LblSTariffNo);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.lblhelp);
            this.Edit.Controls.Add(this.GrdTariff);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(597, 359);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // TxtSTriffNo
            // 
            this.TxtSTriffNo.AcceptsReturn = true;
            this.TxtSTriffNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSTriffNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSTriffNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSTriffNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSTriffNo.ForeColor = System.Drawing.Color.Black;
            this.TxtSTriffNo.Location = new System.Drawing.Point(157, 20);
            this.TxtSTriffNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtSTriffNo.MaxLength = 50;
            this.TxtSTriffNo.Name = "TxtSTriffNo";
            this.TxtSTriffNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSTriffNo.Size = new System.Drawing.Size(110, 23);
            this.TxtSTriffNo.TabIndex = 25;
            this.TxtSTriffNo.Tag = "";
            this.TxtSTriffNo.TextChanged += new System.EventHandler(this.TxtSTriffNo_TextChanged_1);
            this.TxtSTriffNo.DoubleClick += new System.EventHandler(this.TxtSTriffNo_DoubleClick_1);
            this.TxtSTriffNo.Enter += new System.EventHandler(this.TxtSTriffNo_Enter_1);
            this.TxtSTriffNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSTriffNo_KeyDown_1);
            this.TxtSTriffNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSTriffNo_KeyPress_1);
            this.TxtSTriffNo.Leave += new System.EventHandler(this.TxtSTriffNo_Leave_1);
            // 
            // LblSTariffNo
            // 
            this.LblSTariffNo.AutoSize = true;
            this.LblSTariffNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblSTariffNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblSTariffNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSTariffNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSTariffNo.Location = new System.Drawing.Point(75, 24);
            this.LblSTariffNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSTariffNo.Name = "LblSTariffNo";
            this.LblSTariffNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblSTariffNo.Size = new System.Drawing.Size(75, 15);
            this.LblSTariffNo.TabIndex = 24;
            this.LblSTariffNo.Text = "HSN/SAC No:";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(407, 15);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(90, 32);
            this.BtnShowAll.TabIndex = 23;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click_1);
            // 
            // lblhelp
            // 
            this.lblhelp.AutoSize = true;
            this.lblhelp.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp.Location = new System.Drawing.Point(273, 24);
            this.lblhelp.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblhelp.Name = "lblhelp";
            this.lblhelp.Size = new System.Drawing.Size(102, 15);
            this.lblhelp.TabIndex = 22;
            this.lblhelp.Text = "Press F1 For Help";
            this.lblhelp.Visible = false;
            // 
            // GrdTariff
            // 
            this.GrdTariff.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdTariff.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdTariff.ColumnHeadersHeight = 40;
            this.GrdTariff.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdTariff.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn9,
            this.dataGridViewTextBoxColumn10,
            this.dataGridViewImageColumn1,
            this.dataGridViewImageColumn2});
            this.GrdTariff.GridColor = System.Drawing.Color.Black;
            this.GrdTariff.Location = new System.Drawing.Point(4, 69);
            this.GrdTariff.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.GrdTariff.Name = "GrdTariff";
            this.GrdTariff.RowHeadersWidth = 70;
            this.GrdTariff.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdTariff.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdTariff.Size = new System.Drawing.Size(589, 277);
            this.GrdTariff.TabIndex = 17;
            this.GrdTariff.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTariff_CellContentClick_1);
            // 
            // dataGridViewTextBoxColumn9
            // 
            this.dataGridViewTextBoxColumn9.HeaderText = "HSN No";
            this.dataGridViewTextBoxColumn9.Name = "dataGridViewTextBoxColumn9";
            this.dataGridViewTextBoxColumn9.ReadOnly = true;
            this.dataGridViewTextBoxColumn9.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn9.Width = 150;
            // 
            // dataGridViewTextBoxColumn10
            // 
            this.dataGridViewTextBoxColumn10.HeaderText = "HSN Description";
            this.dataGridViewTextBoxColumn10.Name = "dataGridViewTextBoxColumn10";
            this.dataGridViewTextBoxColumn10.ReadOnly = true;
            this.dataGridViewTextBoxColumn10.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn10.Width = 200;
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
            // FrmTariff
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(613, 422);
            this.Controls.Add(this.tabAdd);
            this.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTariff";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "HSN/SAC Details";
            this.Activated += new System.EventHandler(this.FrmTariff_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmTariff_FormClosing);
            this.Load += new System.EventHandler(this.FrmTariff_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmTariff_KeyPress);
            this.tabAdd.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdHsn)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTariff)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.TabControl tabAdd;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.DataGridView GrdTariff;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn9;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn10;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.Label lbls1;
        public System.Windows.Forms.Label LblTariffDescription;
        public System.Windows.Forms.TextBox TxtTariffName;
        private System.Windows.Forms.Label label1;
        public System.Windows.Forms.TextBox TxtTariffCode;
        public System.Windows.Forms.Label LblTariffNo;
        public System.Windows.Forms.TextBox TxtSTriffNo;
        public System.Windows.Forms.Label LblSTariffNo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label lblhelp;
        private System.Windows.Forms.DataGridView GrdHsn;
        private System.Windows.Forms.Button BtnCancel1;
        private System.Windows.Forms.Button BtnSubmit1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;

    }
}