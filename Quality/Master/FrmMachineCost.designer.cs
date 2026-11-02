namespace SWOT_MFG
{
    partial class FrmMachineCost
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMachineCost));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TbInstrument = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.BUTTONCANCEL = new System.Windows.Forms.Button();
            this.BUTTONSUBMIT = new System.Windows.Forms.Button();
            this.TxtProjectName = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtProJectCode = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.GrdMaterialCost = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdIns = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.lblHelp = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.LblLoc = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.LblInsRow = new System.Windows.Forms.Label();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.lblmantory = new System.Windows.Forms.Label();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.SupplierCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.SupplierName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.TbInstrument.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMaterialCost)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdIns)).BeginInit();
            this.SuspendLayout();
            // 
            // TbInstrument
            // 
            this.TbInstrument.Controls.Add(this.Add);
            this.TbInstrument.Controls.Add(this.Edit);
            this.TbInstrument.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbInstrument.Location = new System.Drawing.Point(1, 0);
            this.TbInstrument.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TbInstrument.Name = "TbInstrument";
            this.TbInstrument.SelectedIndex = 0;
            this.TbInstrument.Size = new System.Drawing.Size(1006, 452);
            this.TbInstrument.TabIndex = 0;
            this.TbInstrument.SelectedIndexChanged += new System.EventHandler(this.TbInstrument_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.BUTTONCANCEL);
            this.Add.Controls.Add(this.BUTTONSUBMIT);
            this.Add.Controls.Add(this.TxtProjectName);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtProJectCode);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.GrdMaterialCost);
            this.Add.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.Add.Size = new System.Drawing.Size(998, 424);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // BUTTONCANCEL
            // 
            this.BUTTONCANCEL.BackColor = System.Drawing.Color.White;
            this.BUTTONCANCEL.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BUTTONCANCEL.BackgroundImage")));
            this.BUTTONCANCEL.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BUTTONCANCEL.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BUTTONCANCEL.ForeColor = System.Drawing.Color.White;
            this.BUTTONCANCEL.Location = new System.Drawing.Point(500, 384);
            this.BUTTONCANCEL.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BUTTONCANCEL.Name = "BUTTONCANCEL";
            this.BUTTONCANCEL.Size = new System.Drawing.Size(75, 30);
            this.BUTTONCANCEL.TabIndex = 497;
            this.BUTTONCANCEL.Text = "&Cancel";
            this.BUTTONCANCEL.UseVisualStyleBackColor = false;
            this.BUTTONCANCEL.Click += new System.EventHandler(this.BUTTONCANCEL_Click);
            // 
            // BUTTONSUBMIT
            // 
            this.BUTTONSUBMIT.BackColor = System.Drawing.Color.White;
            this.BUTTONSUBMIT.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BUTTONSUBMIT.BackgroundImage")));
            this.BUTTONSUBMIT.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BUTTONSUBMIT.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BUTTONSUBMIT.ForeColor = System.Drawing.Color.White;
            this.BUTTONSUBMIT.Location = new System.Drawing.Point(423, 384);
            this.BUTTONSUBMIT.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BUTTONSUBMIT.Name = "BUTTONSUBMIT";
            this.BUTTONSUBMIT.Size = new System.Drawing.Size(75, 30);
            this.BUTTONSUBMIT.TabIndex = 496;
            this.BUTTONSUBMIT.Text = "&Submit";
            this.BUTTONSUBMIT.UseVisualStyleBackColor = false;
            this.BUTTONSUBMIT.Click += new System.EventHandler(this.BUTTONSUBMIT_Click);
            // 
            // TxtProjectName
            // 
            this.TxtProjectName.BackColor = System.Drawing.Color.White;
            this.TxtProjectName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProjectName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProjectName.Location = new System.Drawing.Point(478, 14);
            this.TxtProjectName.Name = "TxtProjectName";
            this.TxtProjectName.ReadOnly = true;
            this.TxtProjectName.Size = new System.Drawing.Size(166, 21);
            this.TxtProjectName.TabIndex = 495;
            this.TxtProjectName.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(663, 18);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(58, 15);
            this.label1.TabIndex = 494;
            this.label1.Text = "Press F1 ";
            // 
            // TxtProJectCode
            // 
            this.TxtProJectCode.BackColor = System.Drawing.Color.White;
            this.TxtProJectCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProJectCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProJectCode.Location = new System.Drawing.Point(330, 14);
            this.TxtProJectCode.Name = "TxtProJectCode";
            this.TxtProJectCode.ReadOnly = true;
            this.TxtProJectCode.Size = new System.Drawing.Size(160, 21);
            this.TxtProJectCode.TabIndex = 492;
            this.TxtProJectCode.DoubleClick += new System.EventHandler(this.TxtProJectCode_DoubleClick);
            this.TxtProJectCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProJectCode_KeyDown);
            this.TxtProJectCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProJectCode_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(254, 16);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(70, 15);
            this.label2.TabIndex = 493;
            this.label2.Text = "Project No :";
            // 
            // GrdMaterialCost
            // 
            this.GrdMaterialCost.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdMaterialCost.ColumnInfo = resources.GetString("GrdMaterialCost.ColumnInfo");
            this.GrdMaterialCost.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdMaterialCost.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdMaterialCost.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdMaterialCost.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdMaterialCost.Location = new System.Drawing.Point(29, 60);
            this.GrdMaterialCost.MinimumSize = new System.Drawing.Size(400, 50);
            this.GrdMaterialCost.Name = "GrdMaterialCost";
            this.GrdMaterialCost.Rows.Count = 2;
            this.GrdMaterialCost.Rows.DefaultSize = 20;
            this.GrdMaterialCost.ShowCursor = true;
            this.GrdMaterialCost.Size = new System.Drawing.Size(932, 318);
            this.GrdMaterialCost.StyleInfo = resources.GetString("GrdMaterialCost.StyleInfo");
            this.GrdMaterialCost.TabIndex = 6;
            this.GrdMaterialCost.Tag = "";
            this.GrdMaterialCost.LeaveCell += new System.EventHandler(this.GrdMaterialCost_LeaveCell);
            this.GrdMaterialCost.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdMaterialCost_KeyDown);
            this.GrdMaterialCost.Leave += new System.EventHandler(this.GrdMaterialCost_Leave);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.GrdIns);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.Edit.Size = new System.Drawing.Size(998, 424);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // GrdIns
            // 
            this.GrdIns.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdIns.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdIns.AutoGenerateColumns = false;
            this.GrdIns.ColumnInfo = resources.GetString("GrdIns.ColumnInfo");
            this.GrdIns.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdIns.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdIns.Location = new System.Drawing.Point(197, 67);
            this.GrdIns.Name = "GrdIns";
            this.GrdIns.Rows.Count = 2;
            this.GrdIns.Rows.DefaultSize = 20;
            this.GrdIns.ShowCursor = true;
            this.GrdIns.Size = new System.Drawing.Size(605, 336);
            this.GrdIns.StyleInfo = resources.GetString("GrdIns.StyleInfo");
            this.GrdIns.TabIndex = 381;
            this.GrdIns.TabStop = false;
            this.GrdIns.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdIns_MouseClick);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(447, 17);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(292, 37);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(156, 21);
            this.TxtItemName.TabIndex = 1085;
            this.TxtItemName.Tag = "";
            // 
            // lblHelp
            // 
            this.lblHelp.AutoSize = true;
            this.lblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp.Location = new System.Drawing.Point(451, 41);
            this.lblHelp.Name = "lblHelp";
            this.lblHelp.Size = new System.Drawing.Size(58, 15);
            this.lblHelp.TabIndex = 1084;
            this.lblHelp.Text = "Press F1 ";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(140, 37);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(157, 21);
            this.TxtItemCode.TabIndex = 1082;
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick_1);
            // 
            // LblLoc
            // 
            this.LblLoc.AutoSize = true;
            this.LblLoc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoc.Location = new System.Drawing.Point(64, 37);
            this.LblLoc.Name = "LblLoc";
            this.LblLoc.Size = new System.Drawing.Size(70, 15);
            this.LblLoc.TabIndex = 1083;
            this.LblLoc.Text = "Project No :";
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(31, 85);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(105, 15);
            this.LblHelp1.TabIndex = 1079;
            this.LblHelp1.Text = "Press F1 For Help";
            this.LblHelp1.Visible = false;
            // 
            // LblInsRow
            // 
            this.LblInsRow.AutoSize = true;
            this.LblInsRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsRow.Location = new System.Drawing.Point(364, 85);
            this.LblInsRow.Name = "LblInsRow";
            this.LblInsRow.Size = new System.Drawing.Size(133, 15);
            this.LblInsRow.TabIndex = 1080;
            this.LblInsRow.Text = "Press F3 To Insert Row";
            this.LblInsRow.Visible = false;
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(702, 85);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(139, 15);
            this.LblDelRow.TabIndex = 1081;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            // 
            // lblmantory
            // 
            this.lblmantory.AutoSize = true;
            this.lblmantory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblmantory.ForeColor = System.Drawing.Color.Blue;
            this.lblmantory.Location = new System.Drawing.Point(739, 395);
            this.lblmantory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblmantory.Name = "lblmantory";
            this.lblmantory.Size = new System.Drawing.Size(109, 15);
            this.lblmantory.TabIndex = 0;
            this.lblmantory.Text = "* Mandatory Fields";
            // 
            // dataGridViewTextBoxColumn1
            // 
            dataGridViewCellStyle4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dataGridViewTextBoxColumn1.DefaultCellStyle = dataGridViewCellStyle4;
            this.dataGridViewTextBoxColumn1.HeaderText = "Instrument Code";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // dataGridViewTextBoxColumn2
            // 
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dataGridViewTextBoxColumn2.DefaultCellStyle = dataGridViewCellStyle5;
            this.dataGridViewTextBoxColumn2.HeaderText = "Instrument Name";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 200;
            // 
            // SupplierCode
            // 
            this.SupplierCode.HeaderText = "Type";
            this.SupplierCode.Name = "SupplierCode";
            // 
            // SupplierName
            // 
            this.SupplierName.HeaderText = "Material";
            this.SupplierName.Name = "SupplierName";
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Reference";
            this.Column1.Name = "Column1";
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column1.Width = 150;
            // 
            // Column2
            // 
            dataGridViewCellStyle6.BackColor = System.Drawing.Color.LightGray;
            this.Column2.DefaultCellStyle = dataGridViewCellStyle6;
            this.Column2.HeaderText = "Price/KG";
            this.Column2.Name = "Column2";
            this.Column2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column2.Width = 220;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(388, 380);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 12;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(309, 380);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 11;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.Width = 50;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.Width = 50;
            // 
            // FrmMachineCost
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.AutoValidate = System.Windows.Forms.AutoValidate.Disable;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1011, 450);
            this.Controls.Add(this.TbInstrument);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMachineCost";
            this.Tag = "Machine Cost";
            this.Text = "Machine Cost";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmInstrument_FormClosing);
            this.Load += new System.EventHandler(this.FrmInstrument_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmInstrument_KeyPress);
            this.TbInstrument.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMaterialCost)).EndInit();
            this.Edit.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdIns)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbInstrument;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label lblmantory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.Button BtnSubmit;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdIns;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblInsRow;
        private System.Windows.Forms.Label LblDelRow;
        private DataGridViewEx GrdMC;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Label lblHelp;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.Label LblLoc;
        private System.Windows.Forms.DataGridViewTextBoxColumn SupplierCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn SupplierName;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private TNumEditDataGridViewColumn CustomerPartNo;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdMaterialCost;
        private System.Windows.Forms.TextBox TxtProjectName;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtProJectCode;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button BUTTONCANCEL;
        private System.Windows.Forms.Button BUTTONSUBMIT;
    }
}