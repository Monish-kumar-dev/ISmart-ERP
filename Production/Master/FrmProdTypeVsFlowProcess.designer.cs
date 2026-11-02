namespace SWOT_MFG
{
    partial class FrmProdTypeVsFlowProcess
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProdTypeVsFlowProcess));
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.LblRowDlt = new System.Windows.Forms.Label();
            this.LblInsert = new System.Windows.Forms.Label();
            this.TbCtrlSubconOprMap = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.CmpProduct = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.FlexProduct = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.lblmantory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.groupBox5 = new System.Windows.Forms.GroupBox();
            this.label1 = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtSSubcontractorCode = new System.Windows.Forms.TextBox();
            this.GrdSSubMap = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn9 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn10 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TbCtrlSubconOprMap.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexProduct)).BeginInit();
            this.Edit.SuspendLayout();
            this.groupBox5.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSSubMap)).BeginInit();
            this.SuspendLayout();
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(46, 44);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(53, 15);
            this.LblHelp1.TabIndex = 17;
            this.LblHelp1.Text = "Press F1";
            this.LblHelp1.Visible = false;
            // 
            // LblRowDlt
            // 
            this.LblRowDlt.AutoSize = true;
            this.LblRowDlt.ForeColor = System.Drawing.Color.Blue;
            this.LblRowDlt.Location = new System.Drawing.Point(404, 48);
            this.LblRowDlt.Name = "LblRowDlt";
            this.LblRowDlt.Size = new System.Drawing.Size(131, 15);
            this.LblRowDlt.TabIndex = 9;
            this.LblRowDlt.Text = "Press F2 To Delete Row";
            // 
            // LblInsert
            // 
            this.LblInsert.AutoSize = true;
            this.LblInsert.ForeColor = System.Drawing.Color.Blue;
            this.LblInsert.Location = new System.Drawing.Point(174, 48);
            this.LblInsert.Name = "LblInsert";
            this.LblInsert.Size = new System.Drawing.Size(129, 15);
            this.LblInsert.TabIndex = 19;
            this.LblInsert.Text = "Press F3 To Insert Row";
            this.LblInsert.Visible = false;
            // 
            // TbCtrlSubconOprMap
            // 
            this.TbCtrlSubconOprMap.Controls.Add(this.Add);
            this.TbCtrlSubconOprMap.Controls.Add(this.Edit);
            this.TbCtrlSubconOprMap.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlSubconOprMap.Location = new System.Drawing.Point(-1, -5);
            this.TbCtrlSubconOprMap.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TbCtrlSubconOprMap.Name = "TbCtrlSubconOprMap";
            this.TbCtrlSubconOprMap.SelectedIndex = 0;
            this.TbCtrlSubconOprMap.Size = new System.Drawing.Size(863, 504);
            this.TbCtrlSubconOprMap.TabIndex = 0;
            this.TbCtrlSubconOprMap.SelectedIndexChanged += new System.EventHandler(this.TbCtrlSubconOprMap_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.CmpProduct);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.FlexProduct);
            this.Add.Controls.Add(this.lblmantory);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.LblInsert);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblRowDlt);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(855, 476);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // CmpProduct
            // 
            this.CmpProduct.FormattingEnabled = true;
            this.CmpProduct.Items.AddRange(new object[] {
            "Runner",
            "Repeater",
            "Stranger",
            "Mould",
            "Hose",
            "Cutting",
            "silicon",
            "Extrusion",
            "Boc",
            "Anabond"});
            this.CmpProduct.Location = new System.Drawing.Point(166, 18);
            this.CmpProduct.Name = "CmpProduct";
            this.CmpProduct.Size = new System.Drawing.Size(197, 23);
            this.CmpProduct.TabIndex = 441;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(76, 21);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(84, 15);
            this.label2.TabIndex = 440;
            this.label2.Text = "Product Type :";
            // 
            // FlexProduct
            // 
            this.FlexProduct.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlexProduct.ColumnInfo = resources.GetString("FlexProduct.ColumnInfo");
            this.FlexProduct.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexProduct.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlexProduct.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexProduct.Location = new System.Drawing.Point(7, 66);
            this.FlexProduct.Name = "FlexProduct";
            this.FlexProduct.Rows.Count = 2;
            this.FlexProduct.Rows.DefaultSize = 20;
            this.FlexProduct.Size = new System.Drawing.Size(808, 364);
            this.FlexProduct.StyleInfo = resources.GetString("FlexProduct.StyleInfo");
            this.FlexProduct.TabIndex = 437;
            this.FlexProduct.Tag = "";
            this.FlexProduct.EnterCell += new System.EventHandler(this.FlexProduct_EnterCell);
            this.FlexProduct.Click += new System.EventHandler(this.FlexProduct_Click);
            this.FlexProduct.DoubleClick += new System.EventHandler(this.FlexProduct_DoubleClick);
            this.FlexProduct.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlexProduct_KeyDown);
            this.FlexProduct.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlexProduct_KeyPress);
            // 
            // lblmantory
            // 
            this.lblmantory.AutoSize = true;
            this.lblmantory.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.lblmantory.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblmantory.ForeColor = System.Drawing.Color.Blue;
            this.lblmantory.Location = new System.Drawing.Point(685, 447);
            this.lblmantory.Name = "lblmantory";
            this.lblmantory.Size = new System.Drawing.Size(113, 15);
            this.lblmantory.TabIndex = 23;
            this.lblmantory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(390, 438);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 35);
            this.BtnCancel.TabIndex = 3;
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
            this.BtnSubmit.Location = new System.Drawing.Point(287, 438);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 35);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.groupBox5);
            this.Edit.Controls.Add(this.GrdSSubMap);
            this.Edit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(855, 476);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // groupBox5
            // 
            this.groupBox5.Controls.Add(this.label1);
            this.groupBox5.Controls.Add(this.button1);
            this.groupBox5.Controls.Add(this.BtnShowAll);
            this.groupBox5.Controls.Add(this.label8);
            this.groupBox5.Controls.Add(this.TxtSSubcontractorCode);
            this.groupBox5.Location = new System.Drawing.Point(76, 6);
            this.groupBox5.Name = "groupBox5";
            this.groupBox5.Size = new System.Drawing.Size(624, 66);
            this.groupBox5.TabIndex = 1;
            this.groupBox5.TabStop = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(20, 28);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(84, 15);
            this.label1.TabIndex = 441;
            this.label1.Text = "Product Type :";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(414, 23);
            this.button1.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 30;
            this.button1.Text = "&Get";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(497, 21);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 1;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(307, 29);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(58, 15);
            this.label8.TabIndex = 28;
            this.label8.Text = "Press F1 ";
            this.label8.Visible = false;
            // 
            // TxtSSubcontractorCode
            // 
            this.TxtSSubcontractorCode.AcceptsReturn = true;
            this.TxtSSubcontractorCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSSubcontractorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSSubcontractorCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSSubcontractorCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSSubcontractorCode.ForeColor = System.Drawing.Color.Black;
            this.TxtSSubcontractorCode.Location = new System.Drawing.Point(112, 26);
            this.TxtSSubcontractorCode.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtSSubcontractorCode.MaxLength = 50;
            this.TxtSSubcontractorCode.Name = "TxtSSubcontractorCode";
            this.TxtSSubcontractorCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSSubcontractorCode.Size = new System.Drawing.Size(188, 21);
            this.TxtSSubcontractorCode.TabIndex = 0;
            this.TxtSSubcontractorCode.Tag = "";
            this.TxtSSubcontractorCode.TextChanged += new System.EventHandler(this.TxtSSubcontractorCode_TextChanged);
            this.TxtSSubcontractorCode.DoubleClick += new System.EventHandler(this.TxtSSubcontractorCode_DoubleClick_1);
            this.TxtSSubcontractorCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSSubcontractorCode_KeyDown);
            this.TxtSSubcontractorCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSSubcontractorCode_KeyPress);
            this.TxtSSubcontractorCode.Leave += new System.EventHandler(this.TxtSSubcontractorCode_Leave);
            // 
            // GrdSSubMap
            // 
            this.GrdSSubMap.AllowFiltering = true;
            this.GrdSSubMap.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdSSubMap.AutoResize = true;
            this.GrdSSubMap.ColumnInfo = resources.GetString("GrdSSubMap.ColumnInfo");
            this.GrdSSubMap.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdSSubMap.Location = new System.Drawing.Point(110, 89);
            this.GrdSSubMap.MinimumSize = new System.Drawing.Size(538, 50);
            this.GrdSSubMap.Name = "GrdSSubMap";
            this.GrdSSubMap.Rows.Count = 2;
            this.GrdSSubMap.Rows.DefaultSize = 20;
            this.GrdSSubMap.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.GrdSSubMap.Size = new System.Drawing.Size(538, 294);
            this.GrdSSubMap.StyleInfo = resources.GetString("GrdSSubMap.StyleInfo");
            this.GrdSSubMap.TabIndex = 2;
            this.GrdSSubMap.TabStop = false;
            this.GrdSSubMap.Click += new System.EventHandler(this.GrdSSubMap_Click);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Subcontractor Code";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Subcontractor Name";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 300;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "Product Name";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Operation Code";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.HeaderText = "Operation Name";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.ReadOnly = true;
            // 
            // dataGridViewTextBoxColumn6
            // 
            this.dataGridViewTextBoxColumn6.HeaderText = "Color Code";
            this.dataGridViewTextBoxColumn6.Name = "dataGridViewTextBoxColumn6";
            this.dataGridViewTextBoxColumn6.ReadOnly = true;
            this.dataGridViewTextBoxColumn6.Visible = false;
            // 
            // dataGridViewTextBoxColumn7
            // 
            this.dataGridViewTextBoxColumn7.HeaderText = "Color Name ";
            this.dataGridViewTextBoxColumn7.Name = "dataGridViewTextBoxColumn7";
            this.dataGridViewTextBoxColumn7.ReadOnly = true;
            // 
            // dataGridViewTextBoxColumn8
            // 
            this.dataGridViewTextBoxColumn8.HeaderText = "Conversion Type";
            this.dataGridViewTextBoxColumn8.Name = "dataGridViewTextBoxColumn8";
            this.dataGridViewTextBoxColumn8.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn8.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // dataGridViewTextBoxColumn9
            // 
            this.dataGridViewTextBoxColumn9.HeaderText = "Weight/SQM";
            this.dataGridViewTextBoxColumn9.Name = "dataGridViewTextBoxColumn9";
            this.dataGridViewTextBoxColumn9.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn9.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // dataGridViewTextBoxColumn10
            // 
            this.dataGridViewTextBoxColumn10.HeaderText = "Rate";
            this.dataGridViewTextBoxColumn10.Name = "dataGridViewTextBoxColumn10";
            this.dataGridViewTextBoxColumn10.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn10.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // FrmProdTypeVsFlowProcess
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(874, 510);
            this.Controls.Add(this.TbCtrlSubconOprMap);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.Black;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProdTypeVsFlowProcess";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Tag = "Product Type Wise FlowProcess";
            this.Text = "Product Type Wise Flow Process";
            this.Activated += new System.EventHandler(this.FrmSubconOprMap_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmSubconOprMap_FormClosing);
            this.Load += new System.EventHandler(this.FrmSubconOprMap_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmSubconOprMap_KeyPress);
            this.TbCtrlSubconOprMap.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexProduct)).EndInit();
            this.Edit.ResumeLayout(false);
            this.groupBox5.ResumeLayout(false);
            this.groupBox5.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSSubMap)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblRowDlt;
        private System.Windows.Forms.Label LblInsert;
        private System.Windows.Forms.TabControl TbCtrlSubconOprMap;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TabPage Edit;
        public System.Windows.Forms.TextBox TxtSSubcontractorCode;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label lblmantory;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSSubMap;
        private System.Windows.Forms.GroupBox groupBox5;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn7;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn8;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn9;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn10;
        private CalendarColumn calendarColumn1;
        private CalendarColumn Column9;
        private CalendarColumn calendarColumn2;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexProduct;
        public System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox CmpProduct;
        public System.Windows.Forms.Label label1;
    }
}