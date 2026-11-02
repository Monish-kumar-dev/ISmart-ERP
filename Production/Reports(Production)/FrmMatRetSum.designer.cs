namespace SWOT_MFG
{
    partial class FrmMatRetSum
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
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMatRetSum));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.GrdRejStock = new System.Windows.Forms.DataGridView();
            this.JobCardNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.FGCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn13 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn14 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column9 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TxtIssueNo = new System.Windows.Forms.TextBox();
            this.TxtJobCardNo = new System.Windows.Forms.TextBox();
            this.LblJobCardNo = new System.Windows.Forms.Label();
            this.LblHlp = new System.Windows.Forms.Label();
            this.LblInspNo = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Lblhp1 = new System.Windows.Forms.Label();
            this.LblHp2 = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.LblLocCode = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.LblHp4 = new System.Windows.Forms.Label();
            this.GrdMatRetSum = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.button2 = new System.Windows.Forms.Button();
            this.CmbExport = new System.Windows.Forms.ComboBox();
            this.LblHp5 = new System.Windows.Forms.Label();
            this.TxtMrnNo = new System.Windows.Forms.TextBox();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LblMrnNo = new System.Windows.Forms.Label();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRejStock)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMatRetSum)).BeginInit();
            this.SuspendLayout();
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(24, 40);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(74, 15);
            this.label6.TabIndex = 28;
            this.label6.Text = "Item Name :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(102, 38);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(204, 21);
            this.TxtItemName.TabIndex = 10;
            this.TxtItemName.Tag = "";
            this.TxtItemName.TextChanged += new System.EventHandler(this.TxtItemName_TextChanged);
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick_1);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter_1);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown_1);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress_1);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave_1);
            // 
            // GrdRejStock
            // 
            this.GrdRejStock.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdRejStock.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdRejStock.ColumnHeadersHeight = 40;
            this.GrdRejStock.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdRejStock.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.JobCardNo,
            this.FGCode,
            this.dataGridViewTextBoxColumn13,
            this.dataGridViewTextBoxColumn14,
            this.Column6,
            this.Column7,
            this.Column9,
            this.Column1});
            this.GrdRejStock.GridColor = System.Drawing.Color.Black;
            this.GrdRejStock.Location = new System.Drawing.Point(5, 118);
            this.GrdRejStock.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrdRejStock.Name = "GrdRejStock";
            this.GrdRejStock.RowHeadersWidth = 70;
            this.GrdRejStock.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdRejStock.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.CellSelect;
            this.GrdRejStock.Size = new System.Drawing.Size(1262, 348);
            this.GrdRejStock.TabIndex = 36;
            this.GrdRejStock.Visible = false;
            // 
            // JobCardNo
            // 
            this.JobCardNo.HeaderText = "Insp No";
            this.JobCardNo.Name = "JobCardNo";
            this.JobCardNo.ReadOnly = true;
            this.JobCardNo.Width = 200;
            // 
            // FGCode
            // 
            this.FGCode.HeaderText = "Insp Date";
            this.FGCode.Name = "FGCode";
            this.FGCode.ReadOnly = true;
            this.FGCode.Width = 150;
            // 
            // dataGridViewTextBoxColumn13
            // 
            this.dataGridViewTextBoxColumn13.HeaderText = "GRN No";
            this.dataGridViewTextBoxColumn13.Name = "dataGridViewTextBoxColumn13";
            this.dataGridViewTextBoxColumn13.ReadOnly = true;
            this.dataGridViewTextBoxColumn13.Width = 200;
            // 
            // dataGridViewTextBoxColumn14
            // 
            this.dataGridViewTextBoxColumn14.HeaderText = "Supplier Code";
            this.dataGridViewTextBoxColumn14.Name = "dataGridViewTextBoxColumn14";
            this.dataGridViewTextBoxColumn14.ReadOnly = true;
            this.dataGridViewTextBoxColumn14.Width = 150;
            // 
            // Column6
            // 
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            this.Column6.DefaultCellStyle = dataGridViewCellStyle2;
            this.Column6.HeaderText = "Supplier Name";
            this.Column6.Name = "Column6";
            this.Column6.ReadOnly = true;
            this.Column6.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column6.Width = 200;
            // 
            // Column7
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F0";
            this.Column7.DefaultCellStyle = dataGridViewCellStyle3;
            this.Column7.HeaderText = "Item Code";
            this.Column7.Name = "Column7";
            this.Column7.ReadOnly = true;
            this.Column7.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column7.Width = 150;
            // 
            // Column9
            // 
            this.Column9.HeaderText = "Item Name";
            this.Column9.Name = "Column9";
            this.Column9.ReadOnly = true;
            this.Column9.Width = 200;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Reson";
            this.Column1.Name = "Column1";
            this.Column1.Width = 200;
            // 
            // TxtIssueNo
            // 
            this.TxtIssueNo.AcceptsReturn = true;
            this.TxtIssueNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtIssueNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtIssueNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtIssueNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtIssueNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtIssueNo.Location = new System.Drawing.Point(701, 41);
            this.TxtIssueNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtIssueNo.MaxLength = 100;
            this.TxtIssueNo.Name = "TxtIssueNo";
            this.TxtIssueNo.ReadOnly = true;
            this.TxtIssueNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtIssueNo.Size = new System.Drawing.Size(243, 21);
            this.TxtIssueNo.TabIndex = 2;
            this.TxtIssueNo.Tag = "";
            this.TxtIssueNo.TextChanged += new System.EventHandler(this.TxtIssueNo_TextChanged);
            this.TxtIssueNo.DoubleClick += new System.EventHandler(this.TxtIssueNo_DoubleClick);
            this.TxtIssueNo.Enter += new System.EventHandler(this.TxtIssueNo_Enter);
            this.TxtIssueNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtIssueNo_KeyDown);
            this.TxtIssueNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtIssueNo_KeyPress);
            this.TxtIssueNo.Leave += new System.EventHandler(this.TxtIssueNo_Leave);
            // 
            // TxtJobCardNo
            // 
            this.TxtJobCardNo.BackColor = System.Drawing.Color.White;
            this.TxtJobCardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtJobCardNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtJobCardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtJobCardNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtJobCardNo.Location = new System.Drawing.Point(701, 15);
            this.TxtJobCardNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtJobCardNo.MaxLength = 100;
            this.TxtJobCardNo.Name = "TxtJobCardNo";
            this.TxtJobCardNo.ReadOnly = true;
            this.TxtJobCardNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtJobCardNo.Size = new System.Drawing.Size(243, 21);
            this.TxtJobCardNo.TabIndex = 1;
            this.TxtJobCardNo.TabStop = false;
            this.TxtJobCardNo.Tag = "";
            this.TxtJobCardNo.TextChanged += new System.EventHandler(this.TxtJobCardNo_TextChanged);
            this.TxtJobCardNo.DoubleClick += new System.EventHandler(this.TxtJobCardNo_DoubleClick);
            this.TxtJobCardNo.Enter += new System.EventHandler(this.TxtJobCardNo_Enter);
            this.TxtJobCardNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtJobCardNo_KeyDown);
            this.TxtJobCardNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtJobCardNo_KeyPress);
            this.TxtJobCardNo.Leave += new System.EventHandler(this.TxtJobCardNo_Leave);
            // 
            // LblJobCardNo
            // 
            this.LblJobCardNo.AutoSize = true;
            this.LblJobCardNo.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblJobCardNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblJobCardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblJobCardNo.ForeColor = System.Drawing.Color.Black;
            this.LblJobCardNo.Location = new System.Drawing.Point(619, 16);
            this.LblJobCardNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblJobCardNo.Name = "LblJobCardNo";
            this.LblJobCardNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblJobCardNo.Size = new System.Drawing.Size(78, 15);
            this.LblJobCardNo.TabIndex = 191;
            this.LblJobCardNo.Text = "JobCard No :";
            // 
            // LblHlp
            // 
            this.LblHlp.AutoSize = true;
            this.LblHlp.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHlp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblHlp.Location = new System.Drawing.Point(310, 66);
            this.LblHlp.Name = "LblHlp";
            this.LblHlp.Size = new System.Drawing.Size(105, 15);
            this.LblHlp.TabIndex = 195;
            this.LblHlp.Text = "Press F1 For Help";
            this.LblHlp.Visible = false;
            // 
            // LblInspNo
            // 
            this.LblInspNo.AutoSize = true;
            this.LblInspNo.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblInspNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInspNo.Location = new System.Drawing.Point(635, 43);
            this.LblInspNo.Name = "LblInspNo";
            this.LblInspNo.Size = new System.Drawing.Size(61, 15);
            this.LblInspNo.TabIndex = 196;
            this.LblInspNo.Text = "Issue No :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(362, 326);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 21;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Visible = false;
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(1060, 45);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 32);
            this.BtnProcess.TabIndex = 13;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(262, 326);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 20;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Visible = false;
            // 
            // Lblhp1
            // 
            this.Lblhp1.AutoSize = true;
            this.Lblhp1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.Lblhp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblhp1.ForeColor = System.Drawing.Color.Blue;
            this.Lblhp1.Location = new System.Drawing.Point(310, 41);
            this.Lblhp1.Name = "Lblhp1";
            this.Lblhp1.Size = new System.Drawing.Size(105, 15);
            this.Lblhp1.TabIndex = 197;
            this.Lblhp1.Text = "Press F1 For Help";
            this.Lblhp1.Visible = false;
            // 
            // LblHp2
            // 
            this.LblHp2.AutoSize = true;
            this.LblHp2.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp2.ForeColor = System.Drawing.Color.Blue;
            this.LblHp2.Location = new System.Drawing.Point(951, 42);
            this.LblHp2.Name = "LblHp2";
            this.LblHp2.Size = new System.Drawing.Size(105, 15);
            this.LblHp2.TabIndex = 198;
            this.LblHp2.Text = "Press F1 For Help";
            this.LblHp2.Visible = false;
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.Black;
            this.button1.Location = new System.Drawing.Point(1167, 45);
            this.button1.Margin = new System.Windows.Forms.Padding(4);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(100, 32);
            this.button1.TabIndex = 200;
            this.button1.Text = "&Refresh";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(102, 38);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(159, 21);
            this.TxtItemCode.TabIndex = 202;
            this.TxtItemCode.Tag = "S Item Code";
            this.TxtItemCode.Visible = false;
            // 
            // LblLocCode
            // 
            this.LblLocCode.AutoSize = true;
            this.LblLocCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblLocCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocCode.ForeColor = System.Drawing.Color.Black;
            this.LblLocCode.Location = new System.Drawing.Point(6, 14);
            this.LblLocCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocCode.Name = "LblLocCode";
            this.LblLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocCode.Size = new System.Drawing.Size(92, 15);
            this.LblLocCode.TabIndex = 205;
            this.LblLocCode.Text = "Location Code :";
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.Color.White;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocCode.Location = new System.Drawing.Point(102, 12);
            this.TxtLocCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocCode.MaxLength = 100;
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.ReadOnly = true;
            this.TxtLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocCode.Size = new System.Drawing.Size(81, 21);
            this.TxtLocCode.TabIndex = 204;
            this.TxtLocCode.TabStop = false;
            this.TxtLocCode.Tag = "S Location Code";
            this.TxtLocCode.TextChanged += new System.EventHandler(this.TxtLocCode_TextChanged);
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            this.TxtLocCode.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            // 
            // LblHp4
            // 
            this.LblHp4.AutoSize = true;
            this.LblHp4.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp4.ForeColor = System.Drawing.Color.Blue;
            this.LblHp4.Location = new System.Drawing.Point(309, 14);
            this.LblHp4.Name = "LblHp4";
            this.LblHp4.Size = new System.Drawing.Size(105, 15);
            this.LblHp4.TabIndex = 206;
            this.LblHp4.Text = "Press F1 For Help";
            this.LblHp4.Visible = false;
            // 
            // GrdMatRetSum
            // 
            this.GrdMatRetSum.AllowAddNew = true;
            this.GrdMatRetSum.ColumnInfo = resources.GetString("GrdMatRetSum.ColumnInfo");
            this.GrdMatRetSum.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdMatRetSum.Location = new System.Drawing.Point(4, 118);
            this.GrdMatRetSum.Name = "GrdMatRetSum";
            this.GrdMatRetSum.Rows.DefaultSize = 20;
            this.GrdMatRetSum.Size = new System.Drawing.Size(1357, 455);
            this.GrdMatRetSum.StyleInfo = resources.GetString("GrdMatRetSum.StyleInfo");
            this.GrdMatRetSum.TabIndex = 209;
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.White;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocName.Location = new System.Drawing.Point(182, 12);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.ReadOnly = true;
            this.TxtLocName.Size = new System.Drawing.Size(124, 21);
            this.TxtLocName.TabIndex = 210;
            this.TxtLocName.Tag = "S Item Code";
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.Black;
            this.button2.Location = new System.Drawing.Point(1167, 10);
            this.button2.Margin = new System.Windows.Forms.Padding(4);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(100, 32);
            this.button2.TabIndex = 213;
            this.button2.Text = "&Export";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // CmbExport
            // 
            this.CmbExport.BackColor = System.Drawing.SystemColors.Window;
            this.CmbExport.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbExport.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbExport.Items.AddRange(new object[] {
            "Excel",
            "Pdf"});
            this.CmbExport.Location = new System.Drawing.Point(1058, 14);
            this.CmbExport.Margin = new System.Windows.Forms.Padding(4);
            this.CmbExport.Name = "CmbExport";
            this.CmbExport.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbExport.Size = new System.Drawing.Size(101, 23);
            this.CmbExport.TabIndex = 215;
            this.CmbExport.Tag = "";
            // 
            // LblHp5
            // 
            this.LblHp5.AutoSize = true;
            this.LblHp5.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp5.ForeColor = System.Drawing.Color.Blue;
            this.LblHp5.Location = new System.Drawing.Point(951, 17);
            this.LblHp5.Name = "LblHp5";
            this.LblHp5.Size = new System.Drawing.Size(105, 15);
            this.LblHp5.TabIndex = 218;
            this.LblHp5.Text = "Press F1 For Help";
            this.LblHp5.Visible = false;
            // 
            // TxtMrnNo
            // 
            this.TxtMrnNo.BackColor = System.Drawing.Color.White;
            this.TxtMrnNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMrnNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMrnNo.Location = new System.Drawing.Point(102, 63);
            this.TxtMrnNo.Name = "TxtMrnNo";
            this.TxtMrnNo.ReadOnly = true;
            this.TxtMrnNo.Size = new System.Drawing.Size(204, 21);
            this.TxtMrnNo.TabIndex = 216;
            this.TxtMrnNo.Tag = "";
            this.TxtMrnNo.TextChanged += new System.EventHandler(this.TxtMrnNo_TextChanged);
            this.TxtMrnNo.DoubleClick += new System.EventHandler(this.TxtMrnNo_DoubleClick);
            this.TxtMrnNo.Enter += new System.EventHandler(this.TxtMrnNo_Enter);
            this.TxtMrnNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMrnNo_KeyDown);
            this.TxtMrnNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMrnNo_KeyPress);
            this.TxtMrnNo.Leave += new System.EventHandler(this.TxtMrnNo_Leave);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "JobCard No";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 130;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "JobCard Date";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 270;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "GRN No";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            this.dataGridViewTextBoxColumn3.Width = 200;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Supplier Code";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            this.dataGridViewTextBoxColumn4.Width = 150;
            // 
            // dataGridViewTextBoxColumn5
            // 
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            this.dataGridViewTextBoxColumn5.DefaultCellStyle = dataGridViewCellStyle4;
            this.dataGridViewTextBoxColumn5.HeaderText = "Supplier Name";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.ReadOnly = true;
            this.dataGridViewTextBoxColumn5.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn5.Width = 200;
            // 
            // dataGridViewTextBoxColumn6
            // 
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle5.Format = "F0";
            this.dataGridViewTextBoxColumn6.DefaultCellStyle = dataGridViewCellStyle5;
            this.dataGridViewTextBoxColumn6.HeaderText = "Item Code";
            this.dataGridViewTextBoxColumn6.Name = "dataGridViewTextBoxColumn6";
            this.dataGridViewTextBoxColumn6.ReadOnly = true;
            this.dataGridViewTextBoxColumn6.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn6.Width = 150;
            // 
            // dataGridViewTextBoxColumn7
            // 
            this.dataGridViewTextBoxColumn7.HeaderText = "Item Name";
            this.dataGridViewTextBoxColumn7.Name = "dataGridViewTextBoxColumn7";
            this.dataGridViewTextBoxColumn7.ReadOnly = true;
            this.dataGridViewTextBoxColumn7.Width = 200;
            // 
            // dataGridViewTextBoxColumn8
            // 
            this.dataGridViewTextBoxColumn8.HeaderText = "Reson";
            this.dataGridViewTextBoxColumn8.Name = "dataGridViewTextBoxColumn8";
            this.dataGridViewTextBoxColumn8.Width = 200;
            // 
            // LblMrnNo
            // 
            this.LblMrnNo.AutoSize = true;
            this.LblMrnNo.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblMrnNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMrnNo.Location = new System.Drawing.Point(37, 65);
            this.LblMrnNo.Name = "LblMrnNo";
            this.LblMrnNo.Size = new System.Drawing.Size(61, 15);
            this.LblMrnNo.TabIndex = 224;
            this.LblMrnNo.Text = "MRN No :";
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(701, 66);
            this.TxtAccountYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(108, 21);
            this.TxtAccountYear.TabIndex = 436;
            this.TxtAccountYear.Tag = "";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(611, 67);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(84, 15);
            this.label3.TabIndex = 435;
            this.label3.Text = "Account Year :";
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(790, 91);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 21);
            this.DTP2.TabIndex = 434;
            this.DTP2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(191, 88);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(19, 21);
            this.DTP1.TabIndex = 433;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(639, 94);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 432;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(28, 91);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 431;
            this.label1.Text = "From Date :";
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(701, 91);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.ReadOnly = true;
            this.TxtTo.Size = new System.Drawing.Size(108, 21);
            this.TxtTo.TabIndex = 430;
            this.TxtTo.Tag = "";
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(102, 88);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.ReadOnly = true;
            this.TxtFrom.Size = new System.Drawing.Size(108, 21);
            this.TxtFrom.TabIndex = 429;
            this.TxtFrom.Tag = "";
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            // 
            // FrmMatRetSum
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.ClientSize = new System.Drawing.Size(1359, 562);
            this.Controls.Add(this.TxtAccountYear);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.DTP2);
            this.Controls.Add(this.DTP1);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.LblMrnNo);
            this.Controls.Add(this.LblHp5);
            this.Controls.Add(this.CmbExport);
            this.Controls.Add(this.button2);
            this.Controls.Add(this.TxtLocName);
            this.Controls.Add(this.GrdMatRetSum);
            this.Controls.Add(this.LblHp4);
            this.Controls.Add(this.LblLocCode);
            this.Controls.Add(this.TxtLocCode);
            this.Controls.Add(this.GrdRejStock);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.LblHp2);
            this.Controls.Add(this.Lblhp1);
            this.Controls.Add(this.LblInspNo);
            this.Controls.Add(this.LblHlp);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.TxtItemName);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.TxtIssueNo);
            this.Controls.Add(this.LblJobCardNo);
            this.Controls.Add(this.TxtJobCardNo);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.TxtItemCode);
            this.Controls.Add(this.TxtMrnNo);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.Black;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMatRetSum";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Material Return Summary";
            this.Activated += new System.EventHandler(this.FrmMatRetSum_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMatRetSum_FormClosing);
            this.Load += new System.EventHandler(this.FrmMatRetSum_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdRejStock)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMatRetSum)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        public System.Windows.Forms.TextBox TxtIssueNo;
        public System.Windows.Forms.TextBox TxtJobCardNo;
        public System.Windows.Forms.Label LblJobCardNo;
        private System.Windows.Forms.DataGridView GrdRejStock;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblHlp;
        private System.Windows.Forms.Label LblInspNo;
        private System.Windows.Forms.Label Lblhp1;
        private System.Windows.Forms.Label LblHp2;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.DataGridViewTextBoxColumn JobCardNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn FGCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn13;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn14;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column6;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column7;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column9;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn7;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn8;
        private System.Windows.Forms.TextBox TxtItemCode;
        public System.Windows.Forms.Label LblLocCode;
        public System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Label LblHp4;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdMatRetSum;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.Button button2;
        public System.Windows.Forms.ComboBox CmbExport;
        private System.Windows.Forms.Label LblHp5;
        private System.Windows.Forms.TextBox TxtMrnNo;
        private System.Windows.Forms.Label LblMrnNo;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
    }
}