namespace SWOT_MFG
{
    partial class FrmMatRetInsSum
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMatRetInsSum));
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
            this.TxtInspNo = new System.Windows.Forms.TextBox();
            this.TxtJobCardNo = new System.Windows.Forms.TextBox();
            this.LblJobCardNo = new System.Windows.Forms.Label();
            this.LblInspNo = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.LblLocCode = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.GrdMatRetInsSum = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.button2 = new System.Windows.Forms.Button();
            this.CmbExport = new System.Windows.Forms.ComboBox();
            this.TxtMrnNo = new System.Windows.Forms.TextBox();
            this.LblMrnNo = new System.Windows.Forms.Label();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.txtJC = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.txtMainGroupName = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.txtSubGroupName = new System.Windows.Forms.TextBox();
            this.txtMain = new System.Windows.Forms.TextBox();
            this.txtSub = new System.Windows.Forms.TextBox();
            this.lan = new System.Windows.Forms.Label();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRejStock)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMatRetInsSum)).BeginInit();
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
            this.TxtItemName.Size = new System.Drawing.Size(217, 21);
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
            this.GrdRejStock.AllowUserToAddRows = false;
            this.GrdRejStock.AllowUserToDeleteRows = false;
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
            this.GrdRejStock.Location = new System.Drawing.Point(5, 109);
            this.GrdRejStock.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrdRejStock.Name = "GrdRejStock";
            this.GrdRejStock.ReadOnly = true;
            this.GrdRejStock.RowHeadersWidth = 70;
            this.GrdRejStock.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdRejStock.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.CellSelect;
            this.GrdRejStock.Size = new System.Drawing.Size(1262, 357);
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
            this.Column1.ReadOnly = true;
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
            this.TxtInspNo.Location = new System.Drawing.Point(780, 44);
            this.TxtInspNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtInspNo.MaxLength = 100;
            this.TxtInspNo.Name = "TxtInspNo";
            this.TxtInspNo.ReadOnly = true;
            this.TxtInspNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtInspNo.Size = new System.Drawing.Size(214, 21);
            this.TxtInspNo.TabIndex = 2;
            this.TxtInspNo.Tag = "";
            this.TxtInspNo.TextChanged += new System.EventHandler(this.TxtInspNo_TextChanged);
            this.TxtInspNo.DoubleClick += new System.EventHandler(this.TxtInspNo_DoubleClick);
            this.TxtInspNo.Enter += new System.EventHandler(this.TxtInspNo_Enter);
            this.TxtInspNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtInspNo_KeyDown);
            this.TxtInspNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtInspNo_KeyPress);
            this.TxtInspNo.Leave += new System.EventHandler(this.TxtInspNo_Leave);
            // 
            // TxtJobCardNo
            // 
            this.TxtJobCardNo.BackColor = System.Drawing.Color.White;
            this.TxtJobCardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtJobCardNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtJobCardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtJobCardNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtJobCardNo.Location = new System.Drawing.Point(780, 72);
            this.TxtJobCardNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtJobCardNo.MaxLength = 100;
            this.TxtJobCardNo.Name = "TxtJobCardNo";
            this.TxtJobCardNo.ReadOnly = true;
            this.TxtJobCardNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtJobCardNo.Size = new System.Drawing.Size(214, 21);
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
            this.LblJobCardNo.Location = new System.Drawing.Point(695, 74);
            this.LblJobCardNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblJobCardNo.Name = "LblJobCardNo";
            this.LblJobCardNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblJobCardNo.Size = new System.Drawing.Size(78, 15);
            this.LblJobCardNo.TabIndex = 191;
            this.LblJobCardNo.Text = "JobCard No :";
            // 
            // LblInspNo
            // 
            this.LblInspNo.AutoSize = true;
            this.LblInspNo.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblInspNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInspNo.Location = new System.Drawing.Point(688, 45);
            this.LblInspNo.Name = "LblInspNo";
            this.LblInspNo.Size = new System.Drawing.Size(88, 15);
            this.LblInspNo.TabIndex = 196;
            this.LblInspNo.Text = "Inspection No :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(1104, 45);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 32);
            this.BtnProcess.TabIndex = 13;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.Black;
            this.button1.Location = new System.Drawing.Point(1211, 45);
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
            // GrdMatRetInsSum
            // 
            this.GrdMatRetInsSum.AllowAddNew = true;
            this.GrdMatRetInsSum.ColumnInfo = resources.GetString("GrdMatRetInsSum.ColumnInfo");
            this.GrdMatRetInsSum.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdMatRetInsSum.Location = new System.Drawing.Point(4, 97);
            this.GrdMatRetInsSum.Name = "GrdMatRetInsSum";
            this.GrdMatRetInsSum.Rows.DefaultSize = 20;
            this.GrdMatRetInsSum.Size = new System.Drawing.Size(1315, 476);
            this.GrdMatRetInsSum.StyleInfo = resources.GetString("GrdMatRetInsSum.StyleInfo");
            this.GrdMatRetInsSum.TabIndex = 209;
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.White;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocName.Location = new System.Drawing.Point(182, 12);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.ReadOnly = true;
            this.TxtLocName.Size = new System.Drawing.Size(137, 21);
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
            this.button2.Location = new System.Drawing.Point(1211, 10);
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
            this.CmbExport.Location = new System.Drawing.Point(1102, 14);
            this.CmbExport.Margin = new System.Windows.Forms.Padding(4);
            this.CmbExport.Name = "CmbExport";
            this.CmbExport.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbExport.Size = new System.Drawing.Size(101, 23);
            this.CmbExport.TabIndex = 215;
            this.CmbExport.Tag = "";
            // 
            // TxtMrnNo
            // 
            this.TxtMrnNo.BackColor = System.Drawing.Color.White;
            this.TxtMrnNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMrnNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMrnNo.Location = new System.Drawing.Point(102, 63);
            this.TxtMrnNo.Name = "TxtMrnNo";
            this.TxtMrnNo.ReadOnly = true;
            this.TxtMrnNo.Size = new System.Drawing.Size(217, 21);
            this.TxtMrnNo.TabIndex = 216;
            this.TxtMrnNo.Tag = "";
            this.TxtMrnNo.TextChanged += new System.EventHandler(this.TxtMrnNo_TextChanged);
            this.TxtMrnNo.DoubleClick += new System.EventHandler(this.TxtMrnNo_DoubleClick);
            this.TxtMrnNo.Enter += new System.EventHandler(this.TxtMrnNo_Enter);
            this.TxtMrnNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMrnNo_KeyDown);
            this.TxtMrnNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMrnNo_KeyPress);
            this.TxtMrnNo.Leave += new System.EventHandler(this.TxtMrnNo_Leave);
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
            this.TxtAccountYear.Location = new System.Drawing.Point(510, 127);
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
            this.label3.Location = new System.Drawing.Point(420, 129);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(84, 15);
            this.label3.TabIndex = 435;
            this.label3.Text = "Account Year :";
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(1018, 12);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 21);
            this.DTP2.TabIndex = 434;
            this.DTP2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(813, 13);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 433;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(867, 15);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 432;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(649, 15);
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
            this.TxtTo.Location = new System.Drawing.Point(929, 12);
            this.TxtTo.Name = "TxtTo";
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
            this.TxtFrom.Location = new System.Drawing.Point(724, 13);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(107, 21);
            this.TxtFrom.TabIndex = 429;
            this.TxtFrom.Tag = "";
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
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
            // txtJC
            // 
            this.txtJC.BackColor = System.Drawing.SystemColors.Window;
            this.txtJC.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtJC.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtJC.Location = new System.Drawing.Point(435, 13);
            this.txtJC.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtJC.MaxLength = 50;
            this.txtJC.Name = "txtJC";
            this.txtJC.ReadOnly = true;
            this.txtJC.Size = new System.Drawing.Size(55, 21);
            this.txtJC.TabIndex = 438;
            this.txtJC.Tag = "";
            this.txtJC.TextChanged += new System.EventHandler(this.txtJC_TextChanged);
            this.txtJC.DoubleClick += new System.EventHandler(this.txtJC_DoubleClick);
            this.txtJC.Enter += new System.EventHandler(this.txtJC_Enter);
            this.txtJC.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtJC_KeyDown);
            this.txtJC.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtJC_KeyPress);
            this.txtJC.Leave += new System.EventHandler(this.txtJC_Leave);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(351, 14);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(78, 15);
            this.label4.TabIndex = 437;
            this.label4.Text = "Jc Calendar :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label5.Cursor = System.Windows.Forms.Cursors.Default;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Black;
            this.label5.Location = new System.Drawing.Point(351, 42);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label5.Size = new System.Drawing.Size(78, 15);
            this.label5.TabIndex = 441;
            this.label5.Text = "Main Group :";
            // 
            // txtMainGroupName
            // 
            this.txtMainGroupName.BackColor = System.Drawing.Color.White;
            this.txtMainGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtMainGroupName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtMainGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtMainGroupName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtMainGroupName.Location = new System.Drawing.Point(435, 42);
            this.txtMainGroupName.Margin = new System.Windows.Forms.Padding(4);
            this.txtMainGroupName.MaxLength = 100;
            this.txtMainGroupName.Name = "txtMainGroupName";
            this.txtMainGroupName.ReadOnly = true;
            this.txtMainGroupName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtMainGroupName.Size = new System.Drawing.Size(221, 21);
            this.txtMainGroupName.TabIndex = 440;
            this.txtMainGroupName.TabStop = false;
            this.txtMainGroupName.Tag = "";
            this.txtMainGroupName.DoubleClick += new System.EventHandler(this.txtMainGroupName_DoubleClick);
            this.txtMainGroupName.Enter += new System.EventHandler(this.txtMainGroupName_Enter);
            this.txtMainGroupName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtMainGroupName_KeyDown);
            this.txtMainGroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtMainGroupName_KeyPress);
            this.txtMainGroupName.Leave += new System.EventHandler(this.txtMainGroupName_Leave);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label7.Cursor = System.Windows.Forms.Cursors.Default;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Black;
            this.label7.Location = new System.Drawing.Point(357, 66);
            this.label7.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label7.Name = "label7";
            this.label7.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label7.Size = new System.Drawing.Size(72, 15);
            this.label7.TabIndex = 443;
            this.label7.Text = "Sub Group :";
            // 
            // txtSubGroupName
            // 
            this.txtSubGroupName.BackColor = System.Drawing.Color.White;
            this.txtSubGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSubGroupName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtSubGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSubGroupName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtSubGroupName.Location = new System.Drawing.Point(435, 71);
            this.txtSubGroupName.Margin = new System.Windows.Forms.Padding(4);
            this.txtSubGroupName.MaxLength = 100;
            this.txtSubGroupName.Name = "txtSubGroupName";
            this.txtSubGroupName.ReadOnly = true;
            this.txtSubGroupName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtSubGroupName.Size = new System.Drawing.Size(223, 21);
            this.txtSubGroupName.TabIndex = 442;
            this.txtSubGroupName.TabStop = false;
            this.txtSubGroupName.Tag = "";
            this.txtSubGroupName.DoubleClick += new System.EventHandler(this.txtSubGroupName_DoubleClick);
            this.txtSubGroupName.Enter += new System.EventHandler(this.txtSubGroupName_Enter);
            this.txtSubGroupName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtSubGroupName_KeyDown);
            this.txtSubGroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtSubGroupName_KeyPress);
            this.txtSubGroupName.Leave += new System.EventHandler(this.txtSubGroupName_Leave);
            // 
            // txtMain
            // 
            this.txtMain.BackColor = System.Drawing.Color.White;
            this.txtMain.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtMain.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtMain.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtMain.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtMain.Location = new System.Drawing.Point(519, 42);
            this.txtMain.Margin = new System.Windows.Forms.Padding(4);
            this.txtMain.MaxLength = 100;
            this.txtMain.Name = "txtMain";
            this.txtMain.ReadOnly = true;
            this.txtMain.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtMain.Size = new System.Drawing.Size(65, 21);
            this.txtMain.TabIndex = 446;
            this.txtMain.TabStop = false;
            this.txtMain.Tag = "";
            // 
            // txtSub
            // 
            this.txtSub.BackColor = System.Drawing.Color.White;
            this.txtSub.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSub.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSub.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtSub.Location = new System.Drawing.Point(519, 71);
            this.txtSub.Margin = new System.Windows.Forms.Padding(4);
            this.txtSub.MaxLength = 100;
            this.txtSub.Name = "txtSub";
            this.txtSub.ReadOnly = true;
            this.txtSub.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtSub.Size = new System.Drawing.Size(65, 21);
            this.txtSub.TabIndex = 447;
            this.txtSub.TabStop = false;
            this.txtSub.Tag = "";
            // 
            // lan
            // 
            this.lan.AutoSize = true;
            this.lan.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lan.ForeColor = System.Drawing.Color.Blue;
            this.lan.Location = new System.Drawing.Point(496, 17);
            this.lan.Name = "lan";
            this.lan.Size = new System.Drawing.Size(105, 15);
            this.lan.TabIndex = 448;
            this.lan.Text = "Press F1 For Help";
            this.lan.Visible = false;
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
            this.dataGridViewTextBoxColumn8.ReadOnly = true;
            this.dataGridViewTextBoxColumn8.Width = 200;
            // 
            // FrmMatRetInsSum
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.ClientSize = new System.Drawing.Size(1320, 576);
            this.Controls.Add(this.lan);
            this.Controls.Add(this.label7);
            this.Controls.Add(this.txtSubGroupName);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.txtMainGroupName);
            this.Controls.Add(this.txtJC);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.DTP2);
            this.Controls.Add(this.DTP1);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.LblMrnNo);
            this.Controls.Add(this.CmbExport);
            this.Controls.Add(this.button2);
            this.Controls.Add(this.TxtLocName);
            this.Controls.Add(this.GrdMatRetInsSum);
            this.Controls.Add(this.LblLocCode);
            this.Controls.Add(this.TxtLocCode);
            this.Controls.Add(this.GrdRejStock);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.LblInspNo);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.TxtItemName);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.TxtInspNo);
            this.Controls.Add(this.LblJobCardNo);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.TxtItemCode);
            this.Controls.Add(this.TxtMrnNo);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.TxtJobCardNo);
            this.Controls.Add(this.TxtAccountYear);
            this.Controls.Add(this.txtMain);
            this.Controls.Add(this.txtSub);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.Black;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMatRetInsSum";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Inspection Summary(Line Return)";
            this.Activated += new System.EventHandler(this.FrmMatRetSum_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMatRetSum_FormClosing);
            this.Load += new System.EventHandler(this.FrmMatRetSum_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdRejStock)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMatRetInsSum)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        public System.Windows.Forms.TextBox TxtInspNo;
        public System.Windows.Forms.TextBox TxtJobCardNo;
        public System.Windows.Forms.Label LblJobCardNo;
        private System.Windows.Forms.DataGridView GrdRejStock;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblInspNo;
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
        private C1.Win.C1FlexGrid.C1FlexGrid GrdMatRetInsSum;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.Button button2;
        public System.Windows.Forms.ComboBox CmbExport;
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
        private System.Windows.Forms.TextBox txtJC;
        private System.Windows.Forms.Label label4;
        public System.Windows.Forms.Label label5;
        public System.Windows.Forms.TextBox txtMainGroupName;
        public System.Windows.Forms.Label label7;
        public System.Windows.Forms.TextBox txtSubGroupName;
        public System.Windows.Forms.TextBox txtMain;
        public System.Windows.Forms.TextBox txtSub;
        private System.Windows.Forms.Label lan;
    }
}