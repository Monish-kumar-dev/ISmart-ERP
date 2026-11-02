namespace SWOT_MFG
{
    partial class FrmGrnPendingDetails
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmGrnPendingDetails));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.LblSupplierCode = new System.Windows.Forms.Label();
            this.TxtSuppName = new System.Windows.Forms.TextBox();
            this.GrdRejStock = new System.Windows.Forms.DataGridView();
            this.JobCardNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.FGCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn13 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn14 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column9 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TxtInspNo = new System.Windows.Forms.TextBox();
            this.TxtPONo = new System.Windows.Forms.TextBox();
            this.LblGRNNo = new System.Windows.Forms.Label();
            this.LblHlp = new System.Windows.Forms.Label();
            this.LblInspNo = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Lblhp1 = new System.Windows.Forms.Label();
            this.LblHp2 = new System.Windows.Forms.Label();
            this.LblHp3 = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtSuppCode = new System.Windows.Forms.TextBox();
            this.LblLocCode = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.LblHp4 = new System.Windows.Forms.Label();
            this.CmbReportType = new System.Windows.Forms.ComboBox();
            this.LblReportType = new System.Windows.Forms.Label();
            this.flxGrdRej = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblSCName = new System.Windows.Forms.Label();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.button2 = new System.Windows.Forms.Button();
            this.CmbExport = new System.Windows.Forms.ComboBox();
            this.ChkSchedule = new System.Windows.Forms.CheckBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtSchedule = new System.Windows.Forms.TextBox();
            this.FlexMatReqVsIssue = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.Cmbmonth = new System.Windows.Forms.ComboBox();
            this.LblSchMonth = new System.Windows.Forms.Label();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRejStock)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.flxGrdRej)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlexMatReqVsIssue)).BeginInit();
            this.SuspendLayout();
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(48, 74);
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
            this.TxtItemName.Location = new System.Drawing.Point(126, 72);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(184, 21);
            this.TxtItemName.TabIndex = 10;
            this.TxtItemName.Tag = "S Item Code";
            this.TxtItemName.TextChanged += new System.EventHandler(this.TxtItemName_TextChanged);
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick_1);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter_1);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown_1);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress_1);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave_1);
            // 
            // LblSupplierCode
            // 
            this.LblSupplierCode.AutoSize = true;
            this.LblSupplierCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblSupplierCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSupplierCode.Location = new System.Drawing.Point(673, 47);
            this.LblSupplierCode.Name = "LblSupplierCode";
            this.LblSupplierCode.Size = new System.Drawing.Size(96, 15);
            this.LblSupplierCode.TabIndex = 44;
            this.LblSupplierCode.Text = "Supplier Name :";
            // 
            // TxtSuppName
            // 
            this.TxtSuppName.BackColor = System.Drawing.Color.White;
            this.TxtSuppName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSuppName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSuppName.Location = new System.Drawing.Point(773, 44);
            this.TxtSuppName.Name = "TxtSuppName";
            this.TxtSuppName.ReadOnly = true;
            this.TxtSuppName.Size = new System.Drawing.Size(184, 21);
            this.TxtSuppName.TabIndex = 12;
            this.TxtSuppName.Tag = "S Part Name";
            this.TxtSuppName.TextChanged += new System.EventHandler(this.TxtSuppName_TextChanged);
            this.TxtSuppName.DoubleClick += new System.EventHandler(this.TxtSuppName_DoubleClick);
            this.TxtSuppName.Enter += new System.EventHandler(this.TxtSuppName_Enter);
            this.TxtSuppName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSuppName_KeyDown);
            this.TxtSuppName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSuppName_KeyPress);
            this.TxtSuppName.Leave += new System.EventHandler(this.TxtSuppName_Leave);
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
            this.GrdRejStock.Location = new System.Drawing.Point(5, 127);
            this.GrdRejStock.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrdRejStock.Name = "GrdRejStock";
            this.GrdRejStock.RowHeadersWidth = 70;
            this.GrdRejStock.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdRejStock.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.CellSelect;
            this.GrdRejStock.Size = new System.Drawing.Size(1220, 370);
            this.GrdRejStock.TabIndex = 36;
            this.GrdRejStock.Visible = false;
            this.GrdRejStock.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSubAssemply_RowsAdded);
            this.GrdRejStock.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdSubAssemply_KeyDown);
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
            // TxtInspNo
            // 
            this.TxtInspNo.AcceptsReturn = true;
            this.TxtInspNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtInspNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInspNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtInspNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInspNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtInspNo.Location = new System.Drawing.Point(773, 44);
            this.TxtInspNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtInspNo.MaxLength = 100;
            this.TxtInspNo.Name = "TxtInspNo";
            this.TxtInspNo.ReadOnly = true;
            this.TxtInspNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtInspNo.Size = new System.Drawing.Size(184, 21);
            this.TxtInspNo.TabIndex = 2;
            this.TxtInspNo.Tag = "S Location Name";
            this.TxtInspNo.Visible = false;
            this.TxtInspNo.TextChanged += new System.EventHandler(this.TxtInspNo_TextChanged);
            this.TxtInspNo.DoubleClick += new System.EventHandler(this.TxtInspNo_DoubleClick);
            this.TxtInspNo.Enter += new System.EventHandler(this.TxtInspNo_Enter);
            this.TxtInspNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtInspNo_KeyDown);
            this.TxtInspNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtInspNo_KeyPress);
            this.TxtInspNo.Leave += new System.EventHandler(this.TxtInspNo_Leave);
            // 
            // TxtPONo
            // 
            this.TxtPONo.BackColor = System.Drawing.Color.White;
            this.TxtPONo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPONo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPONo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPONo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPONo.Location = new System.Drawing.Point(126, 42);
            this.TxtPONo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtPONo.MaxLength = 100;
            this.TxtPONo.Name = "TxtPONo";
            this.TxtPONo.ReadOnly = true;
            this.TxtPONo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPONo.Size = new System.Drawing.Size(184, 21);
            this.TxtPONo.TabIndex = 1;
            this.TxtPONo.TabStop = false;
            this.TxtPONo.Tag = "S Location Code";
            this.TxtPONo.TextChanged += new System.EventHandler(this.TxtPONo_TextChanged);
            this.TxtPONo.DoubleClick += new System.EventHandler(this.TxtPONo_DoubleClick);
            this.TxtPONo.Enter += new System.EventHandler(this.TxtPONo_Enter);
            this.TxtPONo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPONo_KeyDown);
            this.TxtPONo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPONo_KeyPress);
            this.TxtPONo.Leave += new System.EventHandler(this.TxtPONo_Leave);
            // 
            // LblGRNNo
            // 
            this.LblGRNNo.AutoSize = true;
            this.LblGRNNo.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblGRNNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblGRNNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGRNNo.ForeColor = System.Drawing.Color.Black;
            this.LblGRNNo.Location = new System.Drawing.Point(5, 44);
            this.LblGRNNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblGRNNo.Name = "LblGRNNo";
            this.LblGRNNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblGRNNo.Size = new System.Drawing.Size(118, 15);
            this.LblGRNNo.TabIndex = 191;
            this.LblGRNNo.Text = "Purchase Order No :";
            // 
            // LblHlp
            // 
            this.LblHlp.AutoSize = true;
            this.LblHlp.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHlp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblHlp.Location = new System.Drawing.Point(319, 44);
            this.LblHlp.Name = "LblHlp";
            this.LblHlp.Size = new System.Drawing.Size(105, 15);
            this.LblHlp.TabIndex = 195;
            this.LblHlp.Text = "Press F1 For Help";
            this.LblHlp.Visible = false;
            // 
            // LblInspNo
            // 
            this.LblInspNo.AutoSize = true;
            this.LblInspNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblInspNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInspNo.Location = new System.Drawing.Point(681, 47);
            this.LblInspNo.Name = "LblInspNo";
            this.LblInspNo.Size = new System.Drawing.Size(88, 15);
            this.LblInspNo.TabIndex = 196;
            this.LblInspNo.Text = "Inspection No :";
            this.LblInspNo.Visible = false;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(362, 272);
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
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(1072, 46);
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
            this.BtnSubmit.Location = new System.Drawing.Point(262, 272);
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
            this.Lblhp1.Location = new System.Drawing.Point(316, 75);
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
            this.LblHp2.Location = new System.Drawing.Point(961, 44);
            this.LblHp2.Name = "LblHp2";
            this.LblHp2.Size = new System.Drawing.Size(105, 15);
            this.LblHp2.TabIndex = 198;
            this.LblHp2.Text = "Press F1 For Help";
            this.LblHp2.Visible = false;
            // 
            // LblHp3
            // 
            this.LblHp3.AutoSize = true;
            this.LblHp3.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp3.ForeColor = System.Drawing.Color.Blue;
            this.LblHp3.Location = new System.Drawing.Point(964, 47);
            this.LblHp3.Name = "LblHp3";
            this.LblHp3.Size = new System.Drawing.Size(105, 15);
            this.LblHp3.TabIndex = 199;
            this.LblHp3.Text = "Press F1 For Help";
            this.LblHp3.Visible = false;
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(1180, 46);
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
            this.TxtItemCode.Location = new System.Drawing.Point(126, 72);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(159, 21);
            this.TxtItemCode.TabIndex = 202;
            this.TxtItemCode.Tag = "S Item Code";
            this.TxtItemCode.Visible = false;
            // 
            // TxtSuppCode
            // 
            this.TxtSuppCode.BackColor = System.Drawing.Color.White;
            this.TxtSuppCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSuppCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSuppCode.Location = new System.Drawing.Point(773, 44);
            this.TxtSuppCode.Name = "TxtSuppCode";
            this.TxtSuppCode.ReadOnly = true;
            this.TxtSuppCode.Size = new System.Drawing.Size(184, 21);
            this.TxtSuppCode.TabIndex = 203;
            this.TxtSuppCode.Tag = "";
            this.TxtSuppCode.Visible = false;
            // 
            // LblLocCode
            // 
            this.LblLocCode.AutoSize = true;
            this.LblLocCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblLocCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocCode.ForeColor = System.Drawing.Color.Black;
            this.LblLocCode.Location = new System.Drawing.Point(31, 15);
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
            this.TxtLocCode.Location = new System.Drawing.Point(126, 12);
            this.TxtLocCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocCode.MaxLength = 100;
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.ReadOnly = true;
            this.TxtLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocCode.Size = new System.Drawing.Size(77, 21);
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
            this.LblHp4.Location = new System.Drawing.Point(319, 14);
            this.LblHp4.Name = "LblHp4";
            this.LblHp4.Size = new System.Drawing.Size(105, 15);
            this.LblHp4.TabIndex = 206;
            this.LblHp4.Text = "Press F1 For Help";
            this.LblHp4.Visible = false;
            // 
            // CmbReportType
            // 
            this.CmbReportType.BackColor = System.Drawing.SystemColors.Window;
            this.CmbReportType.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbReportType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbReportType.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbReportType.Items.AddRange(new object[] {
            "Supplier",
            "SubContractor"});
            this.CmbReportType.Location = new System.Drawing.Point(773, 12);
            this.CmbReportType.Margin = new System.Windows.Forms.Padding(4);
            this.CmbReportType.Name = "CmbReportType";
            this.CmbReportType.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbReportType.Size = new System.Drawing.Size(184, 23);
            this.CmbReportType.TabIndex = 207;
            this.CmbReportType.Tag = "S Party Type";
            this.CmbReportType.TextChanged += new System.EventHandler(this.CmbReportType_TextChanged);
            this.CmbReportType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbReportType_KeyDown);
            this.CmbReportType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbReportType_KeyPress);
            // 
            // LblReportType
            // 
            this.LblReportType.AutoSize = true;
            this.LblReportType.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblReportType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblReportType.Location = new System.Drawing.Point(691, 16);
            this.LblReportType.Name = "LblReportType";
            this.LblReportType.Size = new System.Drawing.Size(79, 15);
            this.LblReportType.TabIndex = 208;
            this.LblReportType.Text = "Report Type :";
            // 
            // flxGrdRej
            // 
            this.flxGrdRej.AllowAddNew = true;
            this.flxGrdRej.ColumnInfo = resources.GetString("flxGrdRej.ColumnInfo");
            this.flxGrdRej.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.flxGrdRej.Location = new System.Drawing.Point(5, 127);
            this.flxGrdRej.Name = "flxGrdRej";
            this.flxGrdRej.Rows.DefaultSize = 20;
            this.flxGrdRej.Size = new System.Drawing.Size(1275, 422);
            this.flxGrdRej.StyleInfo = resources.GetString("flxGrdRej.StyleInfo");
            this.flxGrdRej.TabIndex = 209;
            this.flxGrdRej.EnterCell += new System.EventHandler(this.flxGrdRej_EnterCell);
            // 
            // LblSCName
            // 
            this.LblSCName.AutoSize = true;
            this.LblSCName.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblSCName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSCName.Location = new System.Drawing.Point(642, 47);
            this.LblSCName.Name = "LblSCName";
            this.LblSCName.Size = new System.Drawing.Size(128, 15);
            this.LblSCName.TabIndex = 210;
            this.LblSCName.Text = "SubContractor Name :";
            this.LblSCName.Visible = false;
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.White;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocName.Location = new System.Drawing.Point(202, 12);
            this.TxtLocName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocName.MaxLength = 100;
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.ReadOnly = true;
            this.TxtLocName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocName.Size = new System.Drawing.Size(110, 21);
            this.TxtLocName.TabIndex = 211;
            this.TxtLocName.TabStop = false;
            this.TxtLocName.Tag = "S Location Code";
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.White;
            this.button2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button2.BackgroundImage")));
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.White;
            this.button2.Location = new System.Drawing.Point(1180, 5);
            this.button2.Margin = new System.Windows.Forms.Padding(4);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(100, 32);
            this.button2.TabIndex = 212;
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
            this.CmbExport.Location = new System.Drawing.Point(1072, 10);
            this.CmbExport.Margin = new System.Windows.Forms.Padding(4);
            this.CmbExport.Name = "CmbExport";
            this.CmbExport.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbExport.Size = new System.Drawing.Size(100, 23);
            this.CmbExport.TabIndex = 214;
            this.CmbExport.Tag = "S Party Type";
            // 
            // ChkSchedule
            // 
            this.ChkSchedule.AutoSize = true;
            this.ChkSchedule.Location = new System.Drawing.Point(509, 14);
            this.ChkSchedule.Name = "ChkSchedule";
            this.ChkSchedule.Size = new System.Drawing.Size(78, 19);
            this.ChkSchedule.TabIndex = 215;
            this.ChkSchedule.Text = "Schedule";
            this.ChkSchedule.UseVisualStyleBackColor = true;
            this.ChkSchedule.CheckedChanged += new System.EventHandler(this.ChkSchedule_CheckedChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(966, 75);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(58, 15);
            this.label1.TabIndex = 218;
            this.label1.Text = "Press F1 ";
            this.label1.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(684, 75);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(84, 15);
            this.label2.TabIndex = 217;
            this.label2.Text = "Schedule No :";
            this.label2.Visible = false;
            // 
            // TxtSchedule
            // 
            this.TxtSchedule.BackColor = System.Drawing.Color.White;
            this.TxtSchedule.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSchedule.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSchedule.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSchedule.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSchedule.Location = new System.Drawing.Point(773, 73);
            this.TxtSchedule.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSchedule.MaxLength = 100;
            this.TxtSchedule.Name = "TxtSchedule";
            this.TxtSchedule.ReadOnly = true;
            this.TxtSchedule.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSchedule.Size = new System.Drawing.Size(184, 21);
            this.TxtSchedule.TabIndex = 216;
            this.TxtSchedule.TabStop = false;
            this.TxtSchedule.Tag = "S Location Code";
            this.TxtSchedule.Visible = false;
            this.TxtSchedule.DoubleClick += new System.EventHandler(this.TxtSchedule_DoubleClick);
            this.TxtSchedule.Enter += new System.EventHandler(this.TxtSchedule_Enter);
            this.TxtSchedule.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSchedule_KeyDown);
            this.TxtSchedule.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSchedule_KeyPress);
            this.TxtSchedule.Leave += new System.EventHandler(this.TxtSchedule_Leave);
            // 
            // FlexMatReqVsIssue
            // 
            this.FlexMatReqVsIssue.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.FlexMatReqVsIssue.BackColor = System.Drawing.Color.White;
            this.FlexMatReqVsIssue.BackColorAlternate = System.Drawing.Color.White;
            this.FlexMatReqVsIssue.BackColorBkg = System.Drawing.Color.Ivory;
            this.FlexMatReqVsIssue.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.FlexMatReqVsIssue.BackColorSel = System.Drawing.Color.Wheat;
            this.FlexMatReqVsIssue.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlexMatReqVsIssue.Cols = 14;
            this.FlexMatReqVsIssue.ColumnInfo = resources.GetString("FlexMatReqVsIssue.ColumnInfo");
            this.FlexMatReqVsIssue.FixedCols = 0;
            this.FlexMatReqVsIssue.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlexMatReqVsIssue.ForeColor = System.Drawing.Color.Black;
            this.FlexMatReqVsIssue.ForeColorFixed = System.Drawing.Color.Black;
            this.FlexMatReqVsIssue.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.FlexMatReqVsIssue.GridColor = System.Drawing.Color.Wheat;
            this.FlexMatReqVsIssue.GridColorFixed = System.Drawing.Color.Black;
            this.FlexMatReqVsIssue.Location = new System.Drawing.Point(12, 129);
            this.FlexMatReqVsIssue.Name = "FlexMatReqVsIssue";
            this.FlexMatReqVsIssue.NodeClosedPicture = null;
            this.FlexMatReqVsIssue.NodeOpenPicture = null;
            this.FlexMatReqVsIssue.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.FlexMatReqVsIssue.OutlineCol = 0;
            this.FlexMatReqVsIssue.Rows = 1;
            this.FlexMatReqVsIssue.Size = new System.Drawing.Size(1275, 416);
            this.FlexMatReqVsIssue.StyleInfo = resources.GetString("FlexMatReqVsIssue.StyleInfo");
            this.FlexMatReqVsIssue.TabIndex = 219;
            this.FlexMatReqVsIssue.Tree.Column = 0;
            this.FlexMatReqVsIssue.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.FlexMatReqVsIssue.TreeColor = System.Drawing.Color.DarkGray;
            this.FlexMatReqVsIssue.Visible = false;
            // 
            // Cmbmonth
            // 
            this.Cmbmonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.Cmbmonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Cmbmonth.FormattingEnabled = true;
            this.Cmbmonth.Items.AddRange(new object[] {
            "Select",
            "Jan",
            "Feb",
            "Mar",
            "Apr",
            "May",
            "Jun",
            "Jul",
            "Aug",
            "Sep",
            "Oct",
            "Nov",
            "Dec"});
            this.Cmbmonth.Location = new System.Drawing.Point(773, 102);
            this.Cmbmonth.Margin = new System.Windows.Forms.Padding(4);
            this.Cmbmonth.Name = "Cmbmonth";
            this.Cmbmonth.Size = new System.Drawing.Size(75, 23);
            this.Cmbmonth.TabIndex = 623;
            this.Cmbmonth.Tag = "S Schedule Month";
            this.Cmbmonth.Visible = false;
            // 
            // LblSchMonth
            // 
            this.LblSchMonth.AutoSize = true;
            this.LblSchMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSchMonth.Location = new System.Drawing.Point(664, 104);
            this.LblSchMonth.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSchMonth.Name = "LblSchMonth";
            this.LblSchMonth.Size = new System.Drawing.Size(103, 15);
            this.LblSchMonth.TabIndex = 626;
            this.LblSchMonth.Text = "Schedule Month :";
            this.LblSchMonth.Visible = false;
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
            // FrmGrnPendingDetails
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.ClientSize = new System.Drawing.Size(1285, 552);
            this.Controls.Add(this.Cmbmonth);
            this.Controls.Add(this.LblSchMonth);
            this.Controls.Add(this.FlexMatReqVsIssue);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.TxtSchedule);
            this.Controls.Add(this.ChkSchedule);
            this.Controls.Add(this.CmbExport);
            this.Controls.Add(this.button2);
            this.Controls.Add(this.TxtLocName);
            this.Controls.Add(this.LblHp3);
            this.Controls.Add(this.TxtSuppName);
            this.Controls.Add(this.LblSupplierCode);
            this.Controls.Add(this.TxtSuppCode);
            this.Controls.Add(this.flxGrdRej);
            this.Controls.Add(this.LblReportType);
            this.Controls.Add(this.CmbReportType);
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
            this.Controls.Add(this.TxtInspNo);
            this.Controls.Add(this.LblGRNNo);
            this.Controls.Add(this.TxtPONo);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.TxtItemCode);
            this.Controls.Add(this.LblSCName);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.Black;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmGrnPendingDetails";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Supplier Grn Pending";
            this.Activated += new System.EventHandler(this.FrmJobInitiationNote_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmJobInitiationNote_FormClosing);
            this.Load += new System.EventHandler(this.FrmJobInitiationNote_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdRejStock)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.flxGrdRej)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlexMatReqVsIssue)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Label LblSupplierCode;
        private System.Windows.Forms.TextBox TxtSuppName;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        public System.Windows.Forms.TextBox TxtInspNo;
        public System.Windows.Forms.TextBox TxtPONo;
        public System.Windows.Forms.Label LblGRNNo;
        private System.Windows.Forms.DataGridView GrdRejStock;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblHlp;
        private System.Windows.Forms.Label LblInspNo;
        private System.Windows.Forms.Label Lblhp1;
        private System.Windows.Forms.Label LblHp2;
        private System.Windows.Forms.Label LblHp3;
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
        private System.Windows.Forms.TextBox TxtSuppCode;
        public System.Windows.Forms.Label LblLocCode;
        public System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Label LblHp4;
        public System.Windows.Forms.ComboBox CmbReportType;
        private System.Windows.Forms.Label LblReportType;
        private C1.Win.C1FlexGrid.C1FlexGrid flxGrdRej;
        private System.Windows.Forms.Label LblSCName;
        public System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.Button button2;
        public System.Windows.Forms.ComboBox CmbExport;
        private System.Windows.Forms.CheckBox ChkSchedule;
        private System.Windows.Forms.Label label1;
        public System.Windows.Forms.Label label2;
        public System.Windows.Forms.TextBox TxtSchedule;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlexMatReqVsIssue;
        private System.Windows.Forms.ComboBox Cmbmonth;
        private System.Windows.Forms.Label LblSchMonth;
    }
}