namespace SWOT_MFG
{
    partial class FrmDiscountMaster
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmDiscountMaster));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle8 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle9 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle10 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle11 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            this.tbCntrlStax = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.label1 = new System.Windows.Forms.Label();
            this.CboDiscountType = new System.Windows.Forms.ComboBox();
            this.ChkSlAccQty = new System.Windows.Forms.CheckBox();
            this.TxtPer = new System.Windows.Forms.TextBox();
            this.LblPer = new System.Windows.Forms.Label();
            this.LblCostHelp = new System.Windows.Forms.Label();
            this.TxtDiscountName = new System.Windows.Forms.TextBox();
            this.LblDes = new System.Windows.Forms.Label();
            this.TxtDiscountCode = new System.Windows.Forms.TextBox();
            this.LblTax = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrdLocation = new SWOT_MFG.DataGridViewEx();
            this.Edit = new System.Windows.Forms.TabPage();
            this.label4 = new System.Windows.Forms.Label();
            this.LblEditF1 = new System.Windows.Forms.Label();
            this.TxtSTranNo = new System.Windows.Forms.TextBox();
            this.GrdType = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.PEr = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.Column7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewCheckBoxColumn();
            this.tbCntrlStax.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLocation)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).BeginInit();
            this.SuspendLayout();
            // 
            // tbCntrlStax
            // 
            this.tbCntrlStax.Controls.Add(this.Add);
            this.tbCntrlStax.Controls.Add(this.Edit);
            this.tbCntrlStax.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbCntrlStax.Location = new System.Drawing.Point(2, 1);
            this.tbCntrlStax.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.tbCntrlStax.Name = "tbCntrlStax";
            this.tbCntrlStax.SelectedIndex = 0;
            this.tbCntrlStax.Size = new System.Drawing.Size(737, 407);
            this.tbCntrlStax.TabIndex = 0;
            this.tbCntrlStax.SelectedIndexChanged += new System.EventHandler(this.tbCntrlStax_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.CboDiscountType);
            this.Add.Controls.Add(this.ChkSlAccQty);
            this.Add.Controls.Add(this.TxtPer);
            this.Add.Controls.Add(this.LblPer);
            this.Add.Controls.Add(this.LblCostHelp);
            this.Add.Controls.Add(this.TxtDiscountName);
            this.Add.Controls.Add(this.LblDes);
            this.Add.Controls.Add(this.TxtDiscountCode);
            this.Add.Controls.Add(this.LblTax);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.GrdLocation);
            this.Add.ForeColor = System.Drawing.SystemColors.ControlText;
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.Add.Size = new System.Drawing.Size(729, 379);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(384, 45);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(90, 15);
            this.label1.TabIndex = 369;
            this.label1.Text = "Discount Type :";
            // 
            // CboDiscountType
            // 
            this.CboDiscountType.BackColor = System.Drawing.SystemColors.Window;
            this.CboDiscountType.Cursor = System.Windows.Forms.Cursors.Default;
            this.CboDiscountType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CboDiscountType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CboDiscountType.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CboDiscountType.Items.AddRange(new object[] {
            "Special",
            "Cash"});
            this.CboDiscountType.Location = new System.Drawing.Point(479, 42);
            this.CboDiscountType.Name = "CboDiscountType";
            this.CboDiscountType.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CboDiscountType.Size = new System.Drawing.Size(147, 23);
            this.CboDiscountType.TabIndex = 3;
            this.CboDiscountType.Tag = "S Discount Type";
            this.CboDiscountType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CboDiscountType_KeyPress);
            // 
            // ChkSlAccQty
            // 
            this.ChkSlAccQty.AutoSize = true;
            this.ChkSlAccQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkSlAccQty.ForeColor = System.Drawing.Color.Black;
            this.ChkSlAccQty.Location = new System.Drawing.Point(510, 69);
            this.ChkSlAccQty.Name = "ChkSlAccQty";
            this.ChkSlAccQty.Size = new System.Drawing.Size(86, 19);
            this.ChkSlAccQty.TabIndex = 367;
            this.ChkSlAccQty.Text = "Select All";
            this.ChkSlAccQty.UseVisualStyleBackColor = true;
            this.ChkSlAccQty.CheckedChanged += new System.EventHandler(this.ChkSlAccQty_CheckedChanged);
            // 
            // TxtPer
            // 
            this.TxtPer.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPer.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPer.Location = new System.Drawing.Point(146, 42);
            this.TxtPer.Name = "TxtPer";
            this.TxtPer.Size = new System.Drawing.Size(108, 21);
            this.TxtPer.TabIndex = 2;
            this.TxtPer.Tag = "N Percentage";
            this.TxtPer.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPer_KeyPress);
            // 
            // LblPer
            // 
            this.LblPer.AutoSize = true;
            this.LblPer.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPer.Location = new System.Drawing.Point(48, 44);
            this.LblPer.Name = "LblPer";
            this.LblPer.Size = new System.Drawing.Size(90, 15);
            this.LblPer.TabIndex = 323;
            this.LblPer.Text = "Percentage % :";
            // 
            // LblCostHelp
            // 
            this.LblCostHelp.AutoSize = true;
            this.LblCostHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCostHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblCostHelp.Location = new System.Drawing.Point(624, 514);
            this.LblCostHelp.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblCostHelp.Name = "LblCostHelp";
            this.LblCostHelp.Size = new System.Drawing.Size(101, 15);
            this.LblCostHelp.TabIndex = 321;
            this.LblCostHelp.Text = "Press F1 To Help";
            this.LblCostHelp.Visible = false;
            // 
            // TxtDiscountName
            // 
            this.TxtDiscountName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDiscountName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDiscountName.Location = new System.Drawing.Point(479, 15);
            this.TxtDiscountName.Name = "TxtDiscountName";
            this.TxtDiscountName.Size = new System.Drawing.Size(235, 21);
            this.TxtDiscountName.TabIndex = 1;
            this.TxtDiscountName.Tag = "S Discount Name";
            this.TxtDiscountName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDes_KeyPress);
            // 
            // LblDes
            // 
            this.LblDes.AutoSize = true;
            this.LblDes.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDes.Location = new System.Drawing.Point(402, 16);
            this.LblDes.Name = "LblDes";
            this.LblDes.Size = new System.Drawing.Size(75, 15);
            this.LblDes.TabIndex = 8;
            this.LblDes.Text = "Description :";
            // 
            // TxtDiscountCode
            // 
            this.TxtDiscountCode.BackColor = System.Drawing.Color.LightGray;
            this.TxtDiscountCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDiscountCode.Enabled = false;
            this.TxtDiscountCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDiscountCode.Location = new System.Drawing.Point(146, 15);
            this.TxtDiscountCode.Name = "TxtDiscountCode";
            this.TxtDiscountCode.ReadOnly = true;
            this.TxtDiscountCode.Size = new System.Drawing.Size(111, 21);
            this.TxtDiscountCode.TabIndex = 0;
            this.TxtDiscountCode.Tag = "S Discount Code";
            // 
            // LblTax
            // 
            this.LblTax.AutoSize = true;
            this.LblTax.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTax.Location = new System.Drawing.Point(42, 17);
            this.LblTax.Name = "LblTax";
            this.LblTax.Size = new System.Drawing.Size(93, 15);
            this.LblTax.TabIndex = 6;
            this.LblTax.Text = "Discount Code :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(264, 320);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 5;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click_1);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(365, 320);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 6;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrdLocation
            // 
            this.GrdLocation.BackgroundColor = System.Drawing.Color.White;
            this.GrdLocation.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdLocation.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdLocation.ColumnHeadersHeight = 40;
            this.GrdLocation.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdLocation.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn1,
            this.dataGridViewTextBoxColumn2,
            this.Column3});
            this.GrdLocation.GridColor = System.Drawing.Color.Black;
            this.GrdLocation.Location = new System.Drawing.Point(77, 97);
            this.GrdLocation.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdLocation.Name = "GrdLocation";
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdLocation.RowHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdLocation.RowHeadersWidth = 70;
            this.GrdLocation.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdLocation.Size = new System.Drawing.Size(575, 205);
            this.GrdLocation.TabIndex = 4;
            this.GrdLocation.Tag = "SSO";
            this.GrdLocation.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdLocation_RowsAdded);
            this.GrdLocation.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdLocation_RowsRemoved);
            this.GrdLocation.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdLocation_KeyDown);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.label4);
            this.Edit.Controls.Add(this.LblEditF1);
            this.Edit.Controls.Add(this.TxtSTranNo);
            this.Edit.Controls.Add(this.GrdType);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.ForeColor = System.Drawing.SystemColors.ControlText;
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.Edit.Size = new System.Drawing.Size(729, 379);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label4.Location = new System.Drawing.Point(109, 13);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(93, 15);
            this.label4.TabIndex = 61;
            this.label4.Text = "Discount Code :";
            // 
            // LblEditF1
            // 
            this.LblEditF1.AutoSize = true;
            this.LblEditF1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEditF1.ForeColor = System.Drawing.Color.Blue;
            this.LblEditF1.Location = new System.Drawing.Point(328, 14);
            this.LblEditF1.Name = "LblEditF1";
            this.LblEditF1.Size = new System.Drawing.Size(105, 15);
            this.LblEditF1.TabIndex = 60;
            this.LblEditF1.Text = "Press F1 For Help";
            this.LblEditF1.Visible = false;
            // 
            // TxtSTranNo
            // 
            this.TxtSTranNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSTranNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSTranNo.Location = new System.Drawing.Point(208, 10);
            this.TxtSTranNo.MaxLength = 100;
            this.TxtSTranNo.Name = "TxtSTranNo";
            this.TxtSTranNo.ReadOnly = true;
            this.TxtSTranNo.Size = new System.Drawing.Size(117, 21);
            this.TxtSTranNo.TabIndex = 59;
            this.TxtSTranNo.Tag = "";
            this.TxtSTranNo.TextChanged += new System.EventHandler(this.TxtSTranNo_TextChanged);
            this.TxtSTranNo.DoubleClick += new System.EventHandler(this.TxtSTranNo_DoubleClick);
            this.TxtSTranNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSTranNo_KeyDown);
            this.TxtSTranNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSTranNo_KeyPress);
            // 
            // GrdType
            // 
            this.GrdType.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle6.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle6.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle6.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle6.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle6.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdType.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle6;
            this.GrdType.ColumnHeadersHeight = 40;
            this.GrdType.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdType.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn3,
            this.dataGridViewTextBoxColumn4,
            this.PEr,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdType.GridColor = System.Drawing.Color.Black;
            this.GrdType.Location = new System.Drawing.Point(30, 39);
            this.GrdType.Name = "GrdType";
            this.GrdType.RowHeadersWidth = 70;
            this.GrdType.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdType.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdType.Size = new System.Drawing.Size(669, 245);
            this.GrdType.TabIndex = 57;
            this.GrdType.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdType_CellContentClick);
            this.GrdType.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdType_RowsAdded);
            this.GrdType.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdType_RowsRemoved);
            // 
            // dataGridViewTextBoxColumn3
            // 
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.dataGridViewTextBoxColumn3.DefaultCellStyle = dataGridViewCellStyle7;
            this.dataGridViewTextBoxColumn3.HeaderText = "Discount Code";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            this.dataGridViewTextBoxColumn3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // dataGridViewTextBoxColumn4
            // 
            dataGridViewCellStyle8.Alignment = System.Windows.Forms.DataGridViewContentAlignment.BottomLeft;
            dataGridViewCellStyle8.Format = "F2";
            this.dataGridViewTextBoxColumn4.DefaultCellStyle = dataGridViewCellStyle8;
            this.dataGridViewTextBoxColumn4.HeaderText = "Discount Name";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            this.dataGridViewTextBoxColumn4.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn4.Width = 300;
            // 
            // PEr
            // 
            this.PEr.DecimalLength = 2;
            dataGridViewCellStyle9.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle9.Format = "F2";
            this.PEr.DefaultCellStyle = dataGridViewCellStyle9;
            this.PEr.HeaderText = "%";
            this.PEr.Name = "PEr";
            this.PEr.ReadOnly = true;
            this.PEr.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.PEr.Width = 75;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Width = 60;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Width = 60;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(521, 3);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 58;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // Column7
            // 
            dataGridViewCellStyle10.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle10.Format = "F2";
            this.Column7.DefaultCellStyle = dataGridViewCellStyle10;
            this.Column7.HeaderText = "Tax Code";
            this.Column7.Name = "Column7";
            this.Column7.ReadOnly = true;
            this.Column7.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column7.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column7.Width = 150;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Location Code";
            this.Column1.Name = "Column1";
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column1.Width = 150;
            // 
            // Column8
            // 
            dataGridViewCellStyle11.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle11.Format = "F2";
            this.Column8.DefaultCellStyle = dataGridViewCellStyle11;
            this.Column8.HeaderText = "Location Name";
            this.Column8.Name = "Column8";
            this.Column8.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column8.Width = 250;
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Width = 60;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Width = 60;
            // 
            // dataGridViewTextBoxColumn1
            // 
            dataGridViewCellStyle2.BackColor = System.Drawing.Color.LightGray;
            this.dataGridViewTextBoxColumn1.DefaultCellStyle = dataGridViewCellStyle2;
            this.dataGridViewTextBoxColumn1.HeaderText = "Location Code";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // dataGridViewTextBoxColumn2
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle3.BackColor = System.Drawing.Color.LightGray;
            dataGridViewCellStyle3.Format = "F2";
            this.dataGridViewTextBoxColumn2.DefaultCellStyle = dataGridViewCellStyle3;
            this.dataGridViewTextBoxColumn2.HeaderText = "Location Name";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn2.Width = 250;
            // 
            // Column3
            // 
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle4.Format = "F2";
            dataGridViewCellStyle4.NullValue = false;
            this.Column3.DefaultCellStyle = dataGridViewCellStyle4;
            this.Column3.HeaderText = "Applicable";
            this.Column3.Name = "Column3";
            this.Column3.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // FrmDiscountMaster
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(740, 421);
            this.Controls.Add(this.tbCntrlStax);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmDiscountMaster";
            this.Text = "Discount Master";
            this.Activated += new System.EventHandler(this.FrmDiscountMaster_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmDiscountMaster_FormClosing);
            this.Load += new System.EventHandler(this.FrmDiscountMaster_Load);
            this.tbCntrlStax.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLocation)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tbCntrlStax;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label LblEditF1;
        private System.Windows.Forms.TextBox TxtSTranNo;
        private System.Windows.Forms.Button BtnShowAll;
        private DataGridViewEx GrdType;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.TextBox TxtDiscountCode;
        private System.Windows.Forms.Label LblTax;
        private System.Windows.Forms.TextBox TxtDiscountName;
        private System.Windows.Forms.Label LblDes;
        private System.Windows.Forms.Label LblCostHelp;
        private System.Windows.Forms.TextBox TxtPer;
        private System.Windows.Forms.Label LblPer;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column7;
        private DataGridViewEx GrdLocation;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column8;
        private System.Windows.Forms.CheckBox ChkSlAccQty;
        private System.Windows.Forms.Label label1;
        public System.Windows.Forms.ComboBox CboDiscountType;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private TNumEditDataGridViewColumn PEr;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewCheckBoxColumn Column3;
    }
}