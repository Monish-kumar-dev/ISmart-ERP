namespace SWOT_MFG
{
    partial class FrmBonus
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBonus));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TbCtrlRecon = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.CmbAccYear = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.LblMax = new System.Windows.Forms.Label();
            this.TxtMax = new System.Windows.Forms.TextBox();
            this.LblAccYear = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.TxtTranNo = new System.Windows.Forms.TextBox();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.LblDate = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.GrdBonus = new SWOT_MFG.DataGridViewEx();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column6 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.TxtBonus = new System.Windows.Forms.TextBox();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.LblBonus = new System.Windows.Forms.Label();
            this.LblTDate = new System.Windows.Forms.Label();
            this.LblTranNo = new System.Windows.Forms.Label();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.TxtTranDate = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdSBonus = new SWOT_MFG.DataGridViewEx();
            this.VocherNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.VocherDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column12 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP4 = new System.Windows.Forms.DateTimePicker();
            this.DTP3 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblSTranNo = new System.Windows.Forms.Label();
            this.TxtSTranNo = new System.Windows.Forms.TextBox();
            this.TbCtrlRecon.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdBonus)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSBonus)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlRecon
            // 
            this.TbCtrlRecon.Controls.Add(this.Add);
            this.TbCtrlRecon.Controls.Add(this.Edit);
            this.TbCtrlRecon.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlRecon.Location = new System.Drawing.Point(0, 2);
            this.TbCtrlRecon.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TbCtrlRecon.Name = "TbCtrlRecon";
            this.TbCtrlRecon.SelectedIndex = 0;
            this.TbCtrlRecon.Size = new System.Drawing.Size(919, 510);
            this.TbCtrlRecon.TabIndex = 0;
            this.TbCtrlRecon.SelectedIndexChanged += new System.EventHandler(this.TbCtrlCashReceipts_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.CmbAccYear);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.LblMax);
            this.Add.Controls.Add(this.TxtMax);
            this.Add.Controls.Add(this.LblAccYear);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.TxtTranNo);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.LblDate);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.GrdBonus);
            this.Add.Controls.Add(this.TxtBonus);
            this.Add.Controls.Add(this.TxtAccountYear);
            this.Add.Controls.Add(this.LblBonus);
            this.Add.Controls.Add(this.LblTDate);
            this.Add.Controls.Add(this.LblTranNo);
            this.Add.Controls.Add(this.DTP5);
            this.Add.Controls.Add(this.TxtTranDate);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(911, 482);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // CmbAccYear
            // 
            this.CmbAccYear.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbAccYear.FormattingEnabled = true;
            this.CmbAccYear.Location = new System.Drawing.Point(115, 40);
            this.CmbAccYear.Name = "CmbAccYear";
            this.CmbAccYear.Size = new System.Drawing.Size(128, 23);
            this.CmbAccYear.TabIndex = 277;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(514, 44);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 276;
            this.label1.Text = "*";
            // 
            // LblMax
            // 
            this.LblMax.AutoSize = true;
            this.LblMax.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMax.Location = new System.Drawing.Point(561, 43);
            this.LblMax.Name = "LblMax";
            this.LblMax.Size = new System.Drawing.Size(119, 15);
            this.LblMax.TabIndex = 275;
            this.LblMax.Text = "Max Eligible Bonus :";
            // 
            // TxtMax
            // 
            this.TxtMax.BackColor = System.Drawing.Color.White;
            this.TxtMax.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMax.Location = new System.Drawing.Point(683, 40);
            this.TxtMax.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtMax.Name = "TxtMax";
            this.TxtMax.Size = new System.Drawing.Size(130, 21);
            this.TxtMax.TabIndex = 274;
            this.TxtMax.Tag = "";
            this.TxtMax.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtMax.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMax_KeyPress);
            this.TxtMax.Leave += new System.EventHandler(this.TxtMax_Leave);
            // 
            // LblAccYear
            // 
            this.LblAccYear.AutoSize = true;
            this.LblAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAccYear.Location = new System.Drawing.Point(26, 40);
            this.LblAccYear.Name = "LblAccYear";
            this.LblAccYear.Size = new System.Drawing.Size(84, 15);
            this.LblAccYear.TabIndex = 273;
            this.LblAccYear.Text = "Account Year :";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(795, 458);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 43;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // TxtTranNo
            // 
            this.TxtTranNo.BackColor = System.Drawing.Color.White;
            this.TxtTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTranNo.Location = new System.Drawing.Point(113, 11);
            this.TxtTranNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTranNo.Name = "TxtTranNo";
            this.TxtTranNo.ReadOnly = true;
            this.TxtTranNo.Size = new System.Drawing.Size(130, 21);
            this.TxtTranNo.TabIndex = 272;
            this.TxtTranNo.Tag = "";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(819, 34);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(88, 28);
            this.BtnProcess.TabIndex = 87;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(513, 14);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 84;
            this.label3.Text = "*";
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(529, 13);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(77, 15);
            this.LblDate.TabIndex = 83;
            this.LblDate.Text = "(dd/MM/yyyy)";
            this.LblDate.Visible = false;
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(246, 13);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 80;
            this.LblS1.Text = "*";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(458, 441);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 10;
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
            this.BtnSubmit.Location = new System.Drawing.Point(357, 441);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 9;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // GrdBonus
            // 
            this.GrdBonus.BackgroundColor = System.Drawing.Color.White;
            this.GrdBonus.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdBonus.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdBonus.ColumnHeadersHeight = 40;
            this.GrdBonus.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdBonus.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column1,
            this.Column3,
            this.Column4,
            this.Column5,
            this.Column6});
            this.GrdBonus.GridColor = System.Drawing.Color.Black;
            this.GrdBonus.Location = new System.Drawing.Point(7, 86);
            this.GrdBonus.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdBonus.Name = "GrdBonus";
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdBonus.RowHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdBonus.RowHeadersWidth = 70;
            this.GrdBonus.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdBonus.Size = new System.Drawing.Size(896, 349);
            this.GrdBonus.TabIndex = 8;
            this.GrdBonus.Tag = "SSSOOOD";
            this.GrdBonus.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdBonus_CellEnter);
            this.GrdBonus.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdBonus_RowsAdded);
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Employee Code";
            this.Column1.Name = "Column1";
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column1.Width = 150;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Employee Name";
            this.Column3.Name = "Column3";
            this.Column3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column3.Width = 200;
            // 
            // Column4
            // 
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F2";
            this.Column4.DefaultCellStyle = dataGridViewCellStyle2;
            this.Column4.HeaderText = "Basic";
            this.Column4.Name = "Column4";
            this.Column4.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column4.Width = 150;
            // 
            // Column5
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F2";
            this.Column5.DefaultCellStyle = dataGridViewCellStyle3;
            this.Column5.HeaderText = "DA";
            this.Column5.Name = "Column5";
            this.Column5.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column5.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column5.Width = 150;
            // 
            // Column6
            // 
            this.Column6.DecimalLength = 2;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle4.Format = "F2";
            this.Column6.DefaultCellStyle = dataGridViewCellStyle4;
            this.Column6.HeaderText = "Bonus";
            this.Column6.Name = "Column6";
            this.Column6.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column6.ShowNullWhenZero = true;
            this.Column6.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column6.Width = 150;
            // 
            // TxtBonus
            // 
            this.TxtBonus.BackColor = System.Drawing.Color.White;
            this.TxtBonus.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBonus.Location = new System.Drawing.Point(419, 40);
            this.TxtBonus.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtBonus.Name = "TxtBonus";
            this.TxtBonus.Size = new System.Drawing.Size(91, 21);
            this.TxtBonus.TabIndex = 5;
            this.TxtBonus.Text = "0.00";
            this.TxtBonus.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtBonus.TextChanged += new System.EventHandler(this.TxtBonus_TextChanged);
            this.TxtBonus.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtBalance_KeyPress);
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.Color.White;
            this.TxtAccountYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(113, 40);
            this.TxtAccountYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(130, 21);
            this.TxtAccountYear.TabIndex = 1;
            this.TxtAccountYear.Tag = "";
            this.TxtAccountYear.Visible = false;
            // 
            // LblBonus
            // 
            this.LblBonus.AutoSize = true;
            this.LblBonus.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblBonus.Location = new System.Drawing.Point(353, 43);
            this.LblBonus.Name = "LblBonus";
            this.LblBonus.Size = new System.Drawing.Size(62, 15);
            this.LblBonus.TabIndex = 3;
            this.LblBonus.Text = "Bonus % :";
            // 
            // LblTDate
            // 
            this.LblTDate.AutoSize = true;
            this.LblTDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTDate.Location = new System.Drawing.Point(373, 15);
            this.LblTDate.Name = "LblTDate";
            this.LblTDate.Size = new System.Drawing.Size(42, 15);
            this.LblTDate.TabIndex = 1;
            this.LblTDate.Text = " Date :";
            // 
            // LblTranNo
            // 
            this.LblTranNo.AutoSize = true;
            this.LblTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTranNo.Location = new System.Drawing.Point(14, 12);
            this.LblTranNo.Name = "LblTranNo";
            this.LblTranNo.Size = new System.Drawing.Size(96, 15);
            this.LblTranNo.TabIndex = 0;
            this.LblTranNo.Text = "Transaction No :";
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(492, 12);
            this.DTP5.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 79;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            // 
            // TxtTranDate
            // 
            this.TxtTranDate.BackColor = System.Drawing.Color.White;
            this.TxtTranDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTranDate.Location = new System.Drawing.Point(419, 12);
            this.TxtTranDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTranDate.Name = "TxtTranDate";
            this.TxtTranDate.Size = new System.Drawing.Size(91, 21);
            this.TxtTranDate.TabIndex = 2;
            this.TxtTranDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTranDate_KeyPress);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.GrdSBonus);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.LblSDate);
            this.Edit.Controls.Add(this.DTP4);
            this.Edit.Controls.Add(this.DTP3);
            this.Edit.Controls.Add(this.TxtTo);
            this.Edit.Controls.Add(this.TxtFrom);
            this.Edit.Controls.Add(this.LblTo);
            this.Edit.Controls.Add(this.LblFrom);
            this.Edit.Controls.Add(this.LblHelp);
            this.Edit.Controls.Add(this.LblSTranNo);
            this.Edit.Controls.Add(this.TxtSTranNo);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(911, 482);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // GrdSBonus
            // 
            this.GrdSBonus.BackgroundColor = System.Drawing.Color.White;
            this.GrdSBonus.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle6.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle6.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle6.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle6.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle6.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSBonus.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle6;
            this.GrdSBonus.ColumnHeadersHeight = 40;
            this.GrdSBonus.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSBonus.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.VocherNo,
            this.VocherDate,
            this.Column12,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSBonus.GridColor = System.Drawing.Color.Black;
            this.GrdSBonus.Location = new System.Drawing.Point(134, 68);
            this.GrdSBonus.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdSBonus.Name = "GrdSBonus";
            this.GrdSBonus.RowHeadersWidth = 70;
            this.GrdSBonus.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSBonus.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSBonus.Size = new System.Drawing.Size(647, 404);
            this.GrdSBonus.TabIndex = 0;
            this.GrdSBonus.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSBonus_CellContentClick_1);
            // 
            // VocherNo
            // 
            this.VocherNo.HeaderText = "Transaction No ";
            this.VocherNo.Name = "VocherNo";
            this.VocherNo.ReadOnly = true;
            this.VocherNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.VocherNo.Width = 150;
            // 
            // VocherDate
            // 
            this.VocherDate.HeaderText = "Date";
            this.VocherDate.Name = "VocherDate";
            this.VocherDate.ReadOnly = true;
            this.VocherDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.VocherDate.Width = 150;
            // 
            // Column12
            // 
            this.Column12.HeaderText = "Bonus";
            this.Column12.Name = "Column12";
            this.Column12.ReadOnly = true;
            this.Column12.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column12.Width = 150;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEdit.ToolTipText = "Edit";
            this.GrdEdit.Width = 50;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDelete.ToolTipText = "Delete";
            this.GrdDelete.Width = 50;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(682, 22);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 6;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(320, 8);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(77, 15);
            this.LblSDate.TabIndex = 71;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // DTP4
            // 
            this.DTP4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP4.Location = new System.Drawing.Point(735, 8);
            this.DTP4.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP4.Name = "DTP4";
            this.DTP4.Size = new System.Drawing.Size(18, 21);
            this.DTP4.TabIndex = 4;
            this.DTP4.Visible = false;
            // 
            // DTP3
            // 
            this.DTP3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP3.Location = new System.Drawing.Point(299, 5);
            this.DTP3.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP3.Name = "DTP3";
            this.DTP3.Size = new System.Drawing.Size(18, 21);
            this.DTP3.TabIndex = 2;
            this.DTP3.Visible = false;
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(665, 8);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTo.MaxLength = 100;
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(88, 21);
            this.TxtTo.TabIndex = 3;
            this.TxtTo.Tag = "";
            this.TxtTo.Visible = false;
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(229, 5);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtFrom.MaxLength = 100;
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(88, 21);
            this.TxtFrom.TabIndex = 1;
            this.TxtFrom.Tag = "";
            this.TxtFrom.Visible = false;
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(634, 11);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 66;
            this.LblTo.Text = "To :";
            this.LblTo.Visible = false;
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFrom.Location = new System.Drawing.Point(184, 8);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 65;
            this.LblFrom.Text = "From :";
            this.LblFrom.Visible = false;
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(348, 32);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 64;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblSTranNo
            // 
            this.LblSTranNo.AutoSize = true;
            this.LblSTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSTranNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSTranNo.Location = new System.Drawing.Point(135, 32);
            this.LblSTranNo.Name = "LblSTranNo";
            this.LblSTranNo.Size = new System.Drawing.Size(96, 15);
            this.LblSTranNo.TabIndex = 63;
            this.LblSTranNo.Text = "Transaction No :";
            // 
            // TxtSTranNo
            // 
            this.TxtSTranNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSTranNo.Location = new System.Drawing.Point(236, 30);
            this.TxtSTranNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSTranNo.MaxLength = 50;
            this.TxtSTranNo.Name = "TxtSTranNo";
            this.TxtSTranNo.Size = new System.Drawing.Size(110, 21);
            this.TxtSTranNo.TabIndex = 5;
            this.TxtSTranNo.Tag = "";
            this.TxtSTranNo.TextChanged += new System.EventHandler(this.TxtSTranNo_TextChanged_1);
            this.TxtSTranNo.DoubleClick += new System.EventHandler(this.TxtSTranNo_DoubleClick_1);
            this.TxtSTranNo.Enter += new System.EventHandler(this.TxtSTranNo_Enter_1);
            this.TxtSTranNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSTranNo_KeyDown_1);
            this.TxtSTranNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSTranNo_KeyPress_1);
            this.TxtSTranNo.Leave += new System.EventHandler(this.TxtSTranNo_Leave_1);
            // 
            // FrmBonus
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(918, 513);
            this.Controls.Add(this.TbCtrlRecon);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmBonus";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Bonus";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCashPayments_FormClosing);
            this.Load += new System.EventHandler(this.FrmCashPayments_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmCashPayments_KeyPress);
            this.TbCtrlRecon.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdBonus)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSBonus)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlRecon;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.TextBox TxtBonus;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private System.Windows.Forms.Label LblBonus;
        private System.Windows.Forms.Label LblTranNo;
        private DataGridViewEx GrdBonus;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.DateTimePicker DTP4;
        private System.Windows.Forms.DateTimePicker DTP3;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblSTranNo;
        private System.Windows.Forms.TextBox TxtSTranNo;
        private System.Windows.Forms.Button BtnShowAll;
        private DataGridViewEx GrdSBonus;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TextBox TxtTranNo;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label LblAccYear;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.TextBox TxtTranDate;
        private System.Windows.Forms.Label LblTDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn VocherNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn VocherDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column12;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.Label LblMax;
        private System.Windows.Forms.TextBox TxtMax;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column3;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column5;
        private TNumEditDataGridViewColumn Column6;
        private System.Windows.Forms.ComboBox CmbAccYear;
    }
}