namespace SWOT_MFG
{
    partial class FrmGeneralStandard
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmGeneralStandard));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            this.c1FlexGrid1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Edit = new System.Windows.Forms.TabPage();
            this.button1 = new System.Windows.Forms.Button();
            this.label7 = new System.Windows.Forms.Label();
            this.GrdType = new System.Windows.Forms.DataGridView();
            this.ReturnNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ReturnDt = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.IssueNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LocationCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LocationName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.TxtsRevNo = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.Add = new System.Windows.Forms.TabPage();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtRevDate = new System.Windows.Forms.TextBox();
            this.TxtRevNo = new System.Windows.Forms.TextBox();
            this.TxtIssueDt = new System.Windows.Forms.TextBox();
            this.GrdGenStd = new SWOT_MFG.DataGridViewEx();
            this.StdCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.StdName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.MrpStd = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.lblRetdt = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.LblGrdHlp = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.LblInsRow = new System.Windows.Forms.Label();
            this.lblrow = new System.Windows.Forms.Label();
            this.lblRetno = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.Dtp2 = new System.Windows.Forms.DateTimePicker();
            this.lbls1 = new System.Windows.Forms.Label();
            this.Dtp1 = new System.Windows.Forms.DateTimePicker();
            this.lbls4 = new System.Windows.Forms.Label();
            this.lbldate = new System.Windows.Forms.Label();
            this.TbCtrlGenStd = new System.Windows.Forms.TabControl();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).BeginInit();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGenStd)).BeginInit();
            this.TbCtrlGenStd.SuspendLayout();
            this.SuspendLayout();
            // 
            // c1FlexGrid1
            // 
            this.c1FlexGrid1.ColumnInfo = resources.GetString("c1FlexGrid1.ColumnInfo");
            this.c1FlexGrid1.Location = new System.Drawing.Point(13, 43);
            this.c1FlexGrid1.Name = "c1FlexGrid1";
            this.c1FlexGrid1.Rows.DefaultSize = 19;
            this.c1FlexGrid1.Size = new System.Drawing.Size(906, 234);
            this.c1FlexGrid1.TabIndex = 0;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.button1);
            this.Edit.Controls.Add(this.label7);
            this.Edit.Controls.Add(this.GrdType);
            this.Edit.Controls.Add(this.TxtsRevNo);
            this.Edit.Controls.Add(this.label10);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(919, 337);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(511, 15);
            this.button1.Margin = new System.Windows.Forms.Padding(5, 6, 5, 6);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(100, 34);
            this.button1.TabIndex = 388;
            this.button1.Text = "Show &All";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(386, 27);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(105, 15);
            this.label7.TabIndex = 60;
            this.label7.Text = "Press F1 For Help";
            this.label7.Visible = false;
            // 
            // GrdType
            // 
            this.GrdType.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdType.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdType.ColumnHeadersHeight = 40;
            this.GrdType.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdType.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.ReturnNo,
            this.ReturnDt,
            this.IssueNo,
            this.LocationCode,
            this.LocationName,
            this.dataGridViewImageColumn1,
            this.dataGridViewImageColumn2});
            this.GrdType.GridColor = System.Drawing.Color.Black;
            this.GrdType.Location = new System.Drawing.Point(23, 51);
            this.GrdType.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrdType.Name = "GrdType";
            this.GrdType.RowHeadersWidth = 70;
            this.GrdType.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdType.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdType.Size = new System.Drawing.Size(883, 232);
            this.GrdType.TabIndex = 59;
            this.GrdType.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdType_CellContentClick);
            this.GrdType.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdType_RowsAdded);
            this.GrdType.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdType_RowsRemoved);
            // 
            // ReturnNo
            // 
            this.ReturnNo.DataPropertyName = "ReturnNo";
            this.ReturnNo.HeaderText = "Rev  No";
            this.ReturnNo.Name = "ReturnNo";
            this.ReturnNo.ReadOnly = true;
            this.ReturnNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // ReturnDt
            // 
            this.ReturnDt.DataPropertyName = "ReturnDt";
            this.ReturnDt.HeaderText = "Rev Date";
            this.ReturnDt.Name = "ReturnDt";
            this.ReturnDt.ReadOnly = true;
            this.ReturnDt.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // IssueNo
            // 
            this.IssueNo.DataPropertyName = "IssueNo";
            this.IssueNo.HeaderText = "Standard Code";
            this.IssueNo.Name = "IssueNo";
            this.IssueNo.ReadOnly = true;
            this.IssueNo.Width = 150;
            // 
            // LocationCode
            // 
            this.LocationCode.DataPropertyName = "LocationCode";
            this.LocationCode.HeaderText = "Standard Name";
            this.LocationCode.Name = "LocationCode";
            this.LocationCode.ReadOnly = true;
            this.LocationCode.Width = 200;
            // 
            // LocationName
            // 
            this.LocationName.DataPropertyName = "LocationName";
            this.LocationName.HeaderText = "MRP Std(%)";
            this.LocationName.Name = "LocationName";
            this.LocationName.ReadOnly = true;
            this.LocationName.Width = 110;
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.Width = 75;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.Width = 75;
            // 
            // TxtsRevNo
            // 
            this.TxtsRevNo.BackColor = System.Drawing.Color.White;
            this.TxtsRevNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsRevNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtsRevNo.Location = new System.Drawing.Point(158, 24);
            this.TxtsRevNo.Name = "TxtsRevNo";
            this.TxtsRevNo.Size = new System.Drawing.Size(207, 21);
            this.TxtsRevNo.TabIndex = 55;
            this.TxtsRevNo.Tag = "";
            this.TxtsRevNo.TextChanged += new System.EventHandler(this.TxtsRevNo_TextChanged);
            this.TxtsRevNo.DoubleClick += new System.EventHandler(this.TxtsRevNo_DoubleClick);
            this.TxtsRevNo.Enter += new System.EventHandler(this.TxtsRevNo_Enter);
            this.TxtsRevNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtsRevNo_KeyDown);
            this.TxtsRevNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtsRevNo_KeyPress);
            this.TxtsRevNo.Leave += new System.EventHandler(this.TxtsRevNo_Leave);
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(94, 25);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(53, 15);
            this.label10.TabIndex = 57;
            this.label10.Text = "Rev No :";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(1135, 7);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 58;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.dateTimePicker1);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.TxtRevDate);
            this.Add.Controls.Add(this.TxtRevNo);
            this.Add.Controls.Add(this.TxtIssueDt);
            this.Add.Controls.Add(this.GrdGenStd);
            this.Add.Controls.Add(this.lblRetdt);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.LblGrdHlp);
            this.Add.Controls.Add(this.label12);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.LblInsRow);
            this.Add.Controls.Add(this.lblrow);
            this.Add.Controls.Add(this.lblRetno);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.Dtp2);
            this.Add.Controls.Add(this.lbls1);
            this.Add.Controls.Add(this.Dtp1);
            this.Add.Controls.Add(this.lbls4);
            this.Add.Controls.Add(this.lbldate);
            this.Add.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(919, 337);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Enabled = false;
            this.dateTimePicker1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker1.Location = new System.Drawing.Point(702, 22);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(18, 21);
            this.dateTimePicker1.TabIndex = 203;
            this.dateTimePicker1.TabStop = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(722, 24);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 204;
            this.label4.Text = "*";
            // 
            // TxtRevDate
            // 
            this.TxtRevDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtRevDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRevDate.Enabled = false;
            this.TxtRevDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRevDate.Location = new System.Drawing.Point(622, 22);
            this.TxtRevDate.Name = "TxtRevDate";
            this.TxtRevDate.Size = new System.Drawing.Size(81, 21);
            this.TxtRevDate.TabIndex = 202;
            this.TxtRevDate.TabStop = false;
            this.TxtRevDate.Tag = "D Rev Date";
            // 
            // TxtRevNo
            // 
            this.TxtRevNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtRevNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRevNo.Enabled = false;
            this.TxtRevNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRevNo.Location = new System.Drawing.Point(140, 20);
            this.TxtRevNo.Name = "TxtRevNo";
            this.TxtRevNo.ReadOnly = true;
            this.TxtRevNo.Size = new System.Drawing.Size(107, 21);
            this.TxtRevNo.TabIndex = 15;
            this.TxtRevNo.TabStop = false;
            this.TxtRevNo.Tag = "S Rev No";
            // 
            // TxtIssueDt
            // 
            this.TxtIssueDt.BackColor = System.Drawing.Color.LightGray;
            this.TxtIssueDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtIssueDt.Enabled = false;
            this.TxtIssueDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtIssueDt.Location = new System.Drawing.Point(1016, 57);
            this.TxtIssueDt.Name = "TxtIssueDt";
            this.TxtIssueDt.ReadOnly = true;
            this.TxtIssueDt.Size = new System.Drawing.Size(81, 21);
            this.TxtIssueDt.TabIndex = 3;
            this.TxtIssueDt.TabStop = false;
            // 
            // GrdGenStd
            // 
            this.GrdGenStd.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdGenStd.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdGenStd.ColumnHeadersHeight = 40;
            this.GrdGenStd.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdGenStd.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.StdCode,
            this.StdName,
            this.MrpStd});
            this.GrdGenStd.GridColor = System.Drawing.Color.Black;
            this.GrdGenStd.Location = new System.Drawing.Point(143, 75);
            this.GrdGenStd.Name = "GrdGenStd";
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle6.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle6.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle6.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle6.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle6.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdGenStd.RowHeadersDefaultCellStyle = dataGridViewCellStyle6;
            this.GrdGenStd.RowHeadersWidth = 75;
            this.GrdGenStd.Size = new System.Drawing.Size(606, 193);
            this.GrdGenStd.TabIndex = 2;
            this.GrdGenStd.Tag = "SSN";
            this.GrdGenStd.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdGenStd_CellContentClick);
            this.GrdGenStd.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdGenStd_CellEnter);
            this.GrdGenStd.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdGenStd_CellLeave);
            this.GrdGenStd.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdGenStd_RowsAdded);
            this.GrdGenStd.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdGenStd_RowsRemoved);
            this.GrdGenStd.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdGenStd_KeyDown);
            // 
            // StdCode
            // 
            dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Window;
            this.StdCode.DefaultCellStyle = dataGridViewCellStyle3;
            this.StdCode.HeaderText = "Standard Code";
            this.StdCode.Name = "StdCode";
            this.StdCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.StdCode.Width = 200;
            // 
            // StdName
            // 
            dataGridViewCellStyle4.BackColor = System.Drawing.SystemColors.Window;
            this.StdName.DefaultCellStyle = dataGridViewCellStyle4;
            this.StdName.HeaderText = "Standard Name";
            this.StdName.Name = "StdName";
            this.StdName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.StdName.Width = 200;
            // 
            // MrpStd
            // 
            this.MrpStd.AllowNegative = false;
            this.MrpStd.DecimalLength = 2;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle5.Format = "F2";
            this.MrpStd.DefaultCellStyle = dataGridViewCellStyle5;
            this.MrpStd.HeaderText = "Std(%)";
            this.MrpStd.MaxInputLength = 5;
            this.MrpStd.Name = "MrpStd";
            this.MrpStd.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.MrpStd.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.MrpStd.Width = 125;
            // 
            // lblRetdt
            // 
            this.lblRetdt.AutoSize = true;
            this.lblRetdt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblRetdt.Location = new System.Drawing.Point(548, 25);
            this.lblRetdt.Name = "lblRetdt";
            this.lblRetdt.Size = new System.Drawing.Size(63, 15);
            this.lblRetdt.TabIndex = 201;
            this.lblRetdt.Text = "Rev Date :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(734, 24);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(77, 15);
            this.label5.TabIndex = 205;
            this.label5.Text = "(dd/mm/yyyy)";
            this.label5.Visible = false;
            // 
            // LblGrdHlp
            // 
            this.LblGrdHlp.AutoSize = true;
            this.LblGrdHlp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGrdHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblGrdHlp.Location = new System.Drawing.Point(173, 56);
            this.LblGrdHlp.Name = "LblGrdHlp";
            this.LblGrdHlp.Size = new System.Drawing.Size(125, 15);
            this.LblGrdHlp.TabIndex = 200;
            this.LblGrdHlp.Text = "Press F2 Delete  Row";
            this.LblGrdHlp.Visible = false;
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.ForeColor = System.Drawing.Color.Blue;
            this.label12.Location = new System.Drawing.Point(1050, 487);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(113, 15);
            this.label12.TabIndex = 98;
            this.label12.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(396, 296);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 4;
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
            this.BtnCancel.Location = new System.Drawing.Point(496, 296);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 5;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // LblInsRow
            // 
            this.LblInsRow.AutoSize = true;
            this.LblInsRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsRow.Location = new System.Drawing.Point(544, 57);
            this.LblInsRow.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblInsRow.Name = "LblInsRow";
            this.LblInsRow.Size = new System.Drawing.Size(133, 15);
            this.LblInsRow.TabIndex = 0;
            this.LblInsRow.Text = "Press F3 To Insert Row";
            this.LblInsRow.Visible = false;
            // 
            // lblrow
            // 
            this.lblrow.AutoSize = true;
            this.lblrow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrow.ForeColor = System.Drawing.Color.Blue;
            this.lblrow.Location = new System.Drawing.Point(1050, 90);
            this.lblrow.Name = "lblrow";
            this.lblrow.Size = new System.Drawing.Size(139, 15);
            this.lblrow.TabIndex = 28;
            this.lblrow.Text = "Press F2 To Delete Row";
            this.lblrow.Visible = false;
            // 
            // lblRetno
            // 
            this.lblRetno.AutoSize = true;
            this.lblRetno.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblRetno.Location = new System.Drawing.Point(76, 21);
            this.lblRetno.Name = "lblRetno";
            this.lblRetno.Size = new System.Drawing.Size(53, 15);
            this.lblRetno.TabIndex = 14;
            this.lblRetno.Text = "Rev No :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(1116, 59);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 26;
            this.label1.Text = "*";
            // 
            // Dtp2
            // 
            this.Dtp2.Enabled = false;
            this.Dtp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Dtp2.Location = new System.Drawing.Point(1096, 57);
            this.Dtp2.Name = "Dtp2";
            this.Dtp2.Size = new System.Drawing.Size(18, 21);
            this.Dtp2.TabIndex = 4;
            // 
            // lbls1
            // 
            this.lbls1.AutoSize = true;
            this.lbls1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls1.ForeColor = System.Drawing.Color.Blue;
            this.lbls1.Location = new System.Drawing.Point(253, 22);
            this.lbls1.Name = "lbls1";
            this.lbls1.Size = new System.Drawing.Size(12, 15);
            this.lbls1.TabIndex = 18;
            this.lbls1.Text = "*";
            // 
            // Dtp1
            // 
            this.Dtp1.Enabled = false;
            this.Dtp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Dtp1.Location = new System.Drawing.Point(1096, 30);
            this.Dtp1.Name = "Dtp1";
            this.Dtp1.Size = new System.Drawing.Size(18, 21);
            this.Dtp1.TabIndex = 19;
            this.Dtp1.TabStop = false;
            // 
            // lbls4
            // 
            this.lbls4.AutoSize = true;
            this.lbls4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls4.ForeColor = System.Drawing.Color.Blue;
            this.lbls4.Location = new System.Drawing.Point(1116, 32);
            this.lbls4.Name = "lbls4";
            this.lbls4.Size = new System.Drawing.Size(12, 15);
            this.lbls4.TabIndex = 24;
            this.lbls4.Text = "*";
            // 
            // lbldate
            // 
            this.lbldate.AutoSize = true;
            this.lbldate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbldate.ForeColor = System.Drawing.Color.Blue;
            this.lbldate.Location = new System.Drawing.Point(1128, 32);
            this.lbldate.Name = "lbldate";
            this.lbldate.Size = new System.Drawing.Size(77, 15);
            this.lbldate.TabIndex = 25;
            this.lbldate.Text = "(dd/mm/yyyy)";
            this.lbldate.Visible = false;
            // 
            // TbCtrlGenStd
            // 
            this.TbCtrlGenStd.Controls.Add(this.Add);
            this.TbCtrlGenStd.Controls.Add(this.Edit);
            this.TbCtrlGenStd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlGenStd.Location = new System.Drawing.Point(0, 0);
            this.TbCtrlGenStd.Name = "TbCtrlGenStd";
            this.TbCtrlGenStd.SelectedIndex = 0;
            this.TbCtrlGenStd.Size = new System.Drawing.Size(927, 365);
            this.TbCtrlGenStd.TabIndex = 1;
            this.TbCtrlGenStd.SelectedIndexChanged += new System.EventHandler(this.TbCtrlGenStd_SelectedIndexChanged);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.DataPropertyName = "ReturnNo";
            this.dataGridViewTextBoxColumn1.HeaderText = "Rev  No";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.DataPropertyName = "ReturnDt";
            this.dataGridViewTextBoxColumn2.HeaderText = "Rev Date";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.DataPropertyName = "IssueNo";
            this.dataGridViewTextBoxColumn3.HeaderText = "Standard Code";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            this.dataGridViewTextBoxColumn3.Width = 150;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.DataPropertyName = "LocationCode";
            this.dataGridViewTextBoxColumn4.HeaderText = "Standard Name";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            this.dataGridViewTextBoxColumn4.Width = 250;
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.DataPropertyName = "LocationName";
            this.dataGridViewTextBoxColumn5.HeaderText = "MRP Std(%)";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.ReadOnly = true;
            this.dataGridViewTextBoxColumn5.Width = 110;
            // 
            // FrmGeneralStandard
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(923, 363);
            this.Controls.Add(this.TbCtrlGenStd);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmGeneralStandard";
            this.Text = "General Standard";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmGeneralStandard_FormClosing);
            this.Load += new System.EventHandler(this.FrmGeneralStandard_Load);
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).EndInit();
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGenStd)).EndInit();
            this.TbCtrlGenStd.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private C1.Win.C1FlexGrid.C1FlexGrid c1FlexGrid1;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.DataGridView GrdType;
        private System.Windows.Forms.DataGridViewTextBoxColumn ReturnNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn ReturnDt;
        private System.Windows.Forms.DataGridViewTextBoxColumn IssueNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn LocationCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn LocationName;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.TextBox TxtsRevNo;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtRevDate;
        private System.Windows.Forms.TextBox TxtRevNo;
        private System.Windows.Forms.TextBox TxtIssueDt;
        private DataGridViewEx GrdGenStd;
        private System.Windows.Forms.Label lblRetdt;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label LblGrdHlp;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblInsRow;
        private System.Windows.Forms.Label lblrow;
        private System.Windows.Forms.Label lblRetno;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker Dtp2;
        private System.Windows.Forms.Label lbls1;
        private System.Windows.Forms.DateTimePicker Dtp1;
        private System.Windows.Forms.Label lbls4;
        private System.Windows.Forms.Label lbldate;
        private System.Windows.Forms.TabControl TbCtrlGenStd;
        private System.Windows.Forms.DataGridViewTextBoxColumn StdCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn StdName;
        private TNumEditDataGridViewColumn MrpStd;


    }
}