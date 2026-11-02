namespace SWOT_MFG
{
    partial class FrmServiceTaxAbatement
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmServiceTaxAbatement));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            this.tbCntrlStax = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.lblrow = new System.Windows.Forms.Label();
            this.LblRowInsert = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrdService = new System.Windows.Forms.DataGridView();
            this.Column1 = new SWOT_MFG.DataGridViewEx.DataGridViewUpperCaseTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTDate = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtTransNo = new System.Windows.Forms.TextBox();
            this.LblTranNo = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.label4 = new System.Windows.Forms.Label();
            this.LblEditF1 = new System.Windows.Forms.Label();
            this.TxtSTranNo = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdType = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.tbCntrlStax.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdService)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).BeginInit();
            this.SuspendLayout();
            // 
            // tbCntrlStax
            // 
            this.tbCntrlStax.Controls.Add(this.Add);
            this.tbCntrlStax.Controls.Add(this.Edit);
            this.tbCntrlStax.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbCntrlStax.Location = new System.Drawing.Point(-4, -3);
            this.tbCntrlStax.Name = "tbCntrlStax";
            this.tbCntrlStax.SelectedIndex = 0;
            this.tbCntrlStax.Size = new System.Drawing.Size(957, 379);
            this.tbCntrlStax.TabIndex = 0;
            this.tbCntrlStax.SelectedIndexChanged += new System.EventHandler(this.tbCntrlStax_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.label6);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.lblrow);
            this.Add.Controls.Add(this.LblRowInsert);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.GrdService);
            this.Add.Controls.Add(this.dateTimePicker1);
            this.Add.Controls.Add(this.TxtTDate);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtTransNo);
            this.Add.Controls.Add(this.LblTranNo);
            this.Add.ForeColor = System.Drawing.SystemColors.ControlText;
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(949, 351);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(819, 325);
            this.LblMandatory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 81;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(874, 9);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(12, 15);
            this.label6.TabIndex = 80;
            this.label6.Text = "*";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(239, 13);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(12, 15);
            this.label5.TabIndex = 79;
            this.label5.Text = "*";
            // 
            // lblrow
            // 
            this.lblrow.AutoSize = true;
            this.lblrow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrow.ForeColor = System.Drawing.Color.Blue;
            this.lblrow.Location = new System.Drawing.Point(638, 44);
            this.lblrow.Name = "lblrow";
            this.lblrow.Size = new System.Drawing.Size(139, 15);
            this.lblrow.TabIndex = 78;
            this.lblrow.Text = "Press F2 To Delete Row";
            this.lblrow.Visible = false;
            // 
            // LblRowInsert
            // 
            this.LblRowInsert.AutoSize = true;
            this.LblRowInsert.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowInsert.ForeColor = System.Drawing.Color.Blue;
            this.LblRowInsert.Location = new System.Drawing.Point(234, 44);
            this.LblRowInsert.Name = "LblRowInsert";
            this.LblRowInsert.Size = new System.Drawing.Size(133, 15);
            this.LblRowInsert.TabIndex = 77;
            this.LblRowInsert.Text = "Press F3 To Insert Row";
            this.LblRowInsert.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.White;
            this.label3.Location = new System.Drawing.Point(634, 58);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(123, 15);
            this.label3.TabIndex = 13;
            this.label3.Text = "Person Liable To Pay";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.White;
            this.label2.Location = new System.Drawing.Point(381, 57);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(102, 15);
            this.label2.TabIndex = 12;
            this.label2.Text = "Value Of Services";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(374, 307);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 10;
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
            this.BtnCancel.Location = new System.Drawing.Point(474, 307);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 11;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrdService
            // 
            this.GrdService.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.GrdService.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdService.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdService.ColumnHeadersHeight = 60;
            this.GrdService.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column1,
            this.Column2,
            this.Column3,
            this.Column5,
            this.Column4,
            this.Column6});
            this.GrdService.Location = new System.Drawing.Point(14, 63);
            this.GrdService.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdService.Name = "GrdService";
            this.GrdService.RowHeadersWidth = 50;
            this.GrdService.Size = new System.Drawing.Size(897, 233);
            this.GrdService.TabIndex = 9;
            this.GrdService.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdService_CellEnter);
            this.GrdService.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdService_CellLeave);
            this.GrdService.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdService_RowsAdded);
            this.GrdService.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdService_RowsRemoved);
            this.GrdService.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdService_KeyDown);
            // 
            // Column1
            // 
            this.Column1.DividerWidth = 2;
            this.Column1.HeaderText = "Service";
            this.Column1.Name = "Column1";
            this.Column1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column1.Width = 125;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Service Description";
            this.Column2.Name = "Column2";
            this.Column2.Width = 200;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Abatement(%)";
            this.Column3.Name = "Column3";
            this.Column3.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column3.Width = 125;
            // 
            // Column5
            // 
            this.Column5.HeaderText = "Attract Service Tax(%)";
            this.Column5.Name = "Column5";
            this.Column5.Width = 175;
            // 
            // Column4
            // 
            this.Column4.HeaderText = "Provider(%)";
            this.Column4.Name = "Column4";
            // 
            // Column6
            // 
            this.Column6.HeaderText = "Receipent(%)";
            this.Column6.Name = "Column6";
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker1.Location = new System.Drawing.Point(851, 9);
            this.dateTimePicker1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(20, 21);
            this.dateTimePicker1.TabIndex = 8;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // TxtTDate
            // 
            this.TxtTDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTDate.Location = new System.Drawing.Point(762, 9);
            this.TxtTDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTDate.Name = "TxtTDate";
            this.TxtTDate.Size = new System.Drawing.Size(109, 21);
            this.TxtTDate.TabIndex = 7;
            this.TxtTDate.Tag = "D Date";
            this.TxtTDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTDate_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(673, 10);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(87, 15);
            this.label1.TabIndex = 6;
            this.label1.Text = "Effective Date :";
            // 
            // TxtTransNo
            // 
            this.TxtTransNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTransNo.Location = new System.Drawing.Point(148, 9);
            this.TxtTransNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTransNo.Name = "TxtTransNo";
            this.TxtTransNo.Size = new System.Drawing.Size(88, 21);
            this.TxtTransNo.TabIndex = 5;
            this.TxtTransNo.Tag = "S Transaction No";
            this.TxtTransNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtTransNo_KeyDown);
            this.TxtTransNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTransNo_KeyPress);
            // 
            // LblTranNo
            // 
            this.LblTranNo.AutoSize = true;
            this.LblTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTranNo.Location = new System.Drawing.Point(49, 10);
            this.LblTranNo.Name = "LblTranNo";
            this.LblTranNo.Size = new System.Drawing.Size(96, 15);
            this.LblTranNo.TabIndex = 4;
            this.LblTranNo.Text = "Transaction No :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.label4);
            this.Edit.Controls.Add(this.LblEditF1);
            this.Edit.Controls.Add(this.TxtSTranNo);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.GrdType);
            this.Edit.ForeColor = System.Drawing.SystemColors.ControlText;
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(949, 351);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label4.Location = new System.Drawing.Point(164, 14);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(96, 15);
            this.label4.TabIndex = 61;
            this.label4.Text = "Transaction No :";
            // 
            // LblEditF1
            // 
            this.LblEditF1.AutoSize = true;
            this.LblEditF1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEditF1.ForeColor = System.Drawing.Color.Blue;
            this.LblEditF1.Location = new System.Drawing.Point(422, 15);
            this.LblEditF1.Name = "LblEditF1";
            this.LblEditF1.Size = new System.Drawing.Size(105, 15);
            this.LblEditF1.TabIndex = 60;
            this.LblEditF1.Text = "Press F1 For Help";
            this.LblEditF1.Visible = false;
            // 
            // TxtSTranNo
            // 
            this.TxtSTranNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSTranNo.Location = new System.Drawing.Point(263, 13);
            this.TxtSTranNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSTranNo.MaxLength = 100;
            this.TxtSTranNo.Name = "TxtSTranNo";
            this.TxtSTranNo.ReadOnly = true;
            this.TxtSTranNo.Size = new System.Drawing.Size(155, 21);
            this.TxtSTranNo.TabIndex = 59;
            this.TxtSTranNo.Tag = "";
            this.TxtSTranNo.TextChanged += new System.EventHandler(this.TxtSTranNo_TextChanged);
            this.TxtSTranNo.DoubleClick += new System.EventHandler(this.TxtSTranNo_DoubleClick);
            this.TxtSTranNo.Enter += new System.EventHandler(this.TxtSTranNo_Enter);
            this.TxtSTranNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSTranNo_KeyDown);
            this.TxtSTranNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSTranNo_KeyPress);
            this.TxtSTranNo.Leave += new System.EventHandler(this.TxtSTranNo_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(666, 7);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 58;
            this.BtnShowAll.Text = "Sho&w All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdType
            // 
            this.GrdType.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.GrdType.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdType.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdType.ColumnHeadersHeight = 40;
            this.GrdType.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdType.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn1,
            this.Column7,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdType.GridColor = System.Drawing.Color.Black;
            this.GrdType.Location = new System.Drawing.Point(156, 48);
            this.GrdType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdType.Name = "GrdType";
            this.GrdType.RowHeadersWidth = 70;
            this.GrdType.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdType.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdType.Size = new System.Drawing.Size(637, 291);
            this.GrdType.TabIndex = 57;
            this.GrdType.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdType_CellContentClick);
            this.GrdType.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdType_RowsAdded);
            this.GrdType.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdType_RowsRemoved);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Transaction No";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 200;
            // 
            // Column7
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F2";
            this.Column7.DefaultCellStyle = dataGridViewCellStyle3;
            this.Column7.HeaderText = "Transaction Date";
            this.Column7.Name = "Column7";
            this.Column7.ReadOnly = true;
            this.Column7.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column7.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column7.Width = 200;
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
            // FrmServiceTaxAbatement
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(951, 376);
            this.Controls.Add(this.tbCntrlStax);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmServiceTaxAbatement";
            this.Text = "Service Tax Abatement";
            this.Activated += new System.EventHandler(this.FrmServiceTaxAbatement_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmServiceTaxAbatement_FormClosing);
            this.Load += new System.EventHandler(this.FrmServiceTaxAbatement_Load);
            this.tbCntrlStax.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdService)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tbCntrlStax;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.DataGridView GrdService;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox TxtTDate;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtTransNo;
        private System.Windows.Forms.Label LblTranNo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label LblEditF1;
        private System.Windows.Forms.TextBox TxtSTranNo;
        private System.Windows.Forms.Button BtnShowAll;
        private DataGridViewEx GrdType;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column7;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.Label lblrow;
        private System.Windows.Forms.Label LblRowInsert;
        private DataGridViewEx.DataGridViewUpperCaseTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column3;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column5;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column6;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label LblMandatory;
    }
}