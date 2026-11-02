namespace SWOT_MFG
{
    partial class FrmInvoiceJobcardtrackRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmInvoiceJobcardtrackRpt));
            this.GrdProdEntry = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.progressBar1 = new System.Windows.Forms.ProgressBar();
            this.TxtSLocationCode = new System.Windows.Forms.TextBox();
            this.CmbExport = new System.Windows.Forms.ComboBox();
            this.button2 = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblHp1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtSPartNo = new System.Windows.Forms.TextBox();
            this.LblHp4 = new System.Windows.Forms.Label();
            this.LblLocCode = new System.Windows.Forms.Label();
            this.button3 = new System.Windows.Forms.Button();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.txtQty = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtItemcode = new System.Windows.Forms.TextBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtJobCardNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdProdEntry)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdProdEntry
            // 
            this.GrdProdEntry.AllowEditing = false;
            this.GrdProdEntry.AllowFiltering = true;
            this.GrdProdEntry.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            this.GrdProdEntry.ColumnInfo = resources.GetString("GrdProdEntry.ColumnInfo");
            this.GrdProdEntry.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdProdEntry.Location = new System.Drawing.Point(5, 90);
            this.GrdProdEntry.Name = "GrdProdEntry";
            this.GrdProdEntry.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.GrdProdEntry.Rows.DefaultSize = 20;
            this.GrdProdEntry.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.AlwaysVisible;
            this.GrdProdEntry.Size = new System.Drawing.Size(1146, 464);
            this.GrdProdEntry.StyleInfo = resources.GetString("GrdProdEntry.StyleInfo");
            this.GrdProdEntry.TabIndex = 233;
            this.GrdProdEntry.AfterSort += new C1.Win.C1FlexGrid.SortColEventHandler(this.GrdProdEntry_AfterSort);
            // 
            // progressBar1
            // 
            this.progressBar1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(255)))), ((int)(((byte)(255)))));
            this.progressBar1.ForeColor = System.Drawing.Color.Red;
            this.progressBar1.Location = new System.Drawing.Point(714, 62);
            this.progressBar1.Name = "progressBar1";
            this.progressBar1.Size = new System.Drawing.Size(199, 23);
            this.progressBar1.TabIndex = 491;
            this.progressBar1.Visible = false;
            // 
            // TxtSLocationCode
            // 
            this.TxtSLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtSLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSLocationCode.Location = new System.Drawing.Point(139, 13);
            this.TxtSLocationCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSLocationCode.MaxLength = 100;
            this.TxtSLocationCode.Name = "TxtSLocationCode";
            this.TxtSLocationCode.ReadOnly = true;
            this.TxtSLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSLocationCode.Size = new System.Drawing.Size(105, 21);
            this.TxtSLocationCode.TabIndex = 484;
            this.TxtSLocationCode.TabStop = false;
            this.TxtSLocationCode.Tag = "";
            this.TxtSLocationCode.DoubleClick += new System.EventHandler(this.TxtSLocation_DoubleClick);
            this.TxtSLocationCode.Enter += new System.EventHandler(this.TxtSLocation_Enter);
            this.TxtSLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSLocation_KeyDown);
            this.TxtSLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSLocation_KeyPress);
            this.TxtSLocationCode.Leave += new System.EventHandler(this.TxtSLocation_Leave);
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
            this.CmbExport.Location = new System.Drawing.Point(1069, 42);
            this.CmbExport.Margin = new System.Windows.Forms.Padding(4);
            this.CmbExport.Name = "CmbExport";
            this.CmbExport.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbExport.Size = new System.Drawing.Size(42, 23);
            this.CmbExport.TabIndex = 483;
            this.CmbExport.Tag = "";
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.Black;
            this.button2.Location = new System.Drawing.Point(932, 41);
            this.button2.Margin = new System.Windows.Forms.Padding(4);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(90, 25);
            this.button2.TabIndex = 482;
            this.button2.Text = "&Export";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.Black;
            this.button1.Location = new System.Drawing.Point(1027, 9);
            this.button1.Margin = new System.Windows.Forms.Padding(4);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(90, 25);
            this.button1.TabIndex = 481;
            this.button1.Text = "&Refresh";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(932, 9);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(90, 25);
            this.BtnProcess.TabIndex = 480;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblHp1
            // 
            this.LblHp1.AutoSize = true;
            this.LblHp1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblHp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHp1.Location = new System.Drawing.Point(684, 43);
            this.LblHp1.Name = "LblHp1";
            this.LblHp1.Size = new System.Drawing.Size(55, 15);
            this.LblHp1.TabIndex = 476;
            this.LblHp1.Text = "Press F1";
            this.LblHp1.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(63, 38);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(70, 15);
            this.label2.TabIndex = 475;
            this.label2.Text = "Invoice No :";
            // 
            // TxtSPartNo
            // 
            this.TxtSPartNo.BackColor = System.Drawing.Color.White;
            this.TxtSPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSPartNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSPartNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSPartNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSPartNo.Location = new System.Drawing.Point(139, 39);
            this.TxtSPartNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSPartNo.MaxLength = 100;
            this.TxtSPartNo.Name = "TxtSPartNo";
            this.TxtSPartNo.ReadOnly = true;
            this.TxtSPartNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSPartNo.Size = new System.Drawing.Size(224, 21);
            this.TxtSPartNo.TabIndex = 474;
            this.TxtSPartNo.TabStop = false;
            this.TxtSPartNo.Tag = "";
            this.TxtSPartNo.DoubleClick += new System.EventHandler(this.TxtSPartNo_DoubleClick);
            this.TxtSPartNo.Enter += new System.EventHandler(this.TxtSPartNo_Enter);
            this.TxtSPartNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSPartNo_KeyDown);
            this.TxtSPartNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSPartNo_KeyPress);
            this.TxtSPartNo.Leave += new System.EventHandler(this.TxtSPartNo_Leave);
            // 
            // LblHp4
            // 
            this.LblHp4.AutoSize = true;
            this.LblHp4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblHp4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp4.ForeColor = System.Drawing.Color.Blue;
            this.LblHp4.Location = new System.Drawing.Point(418, 15);
            this.LblHp4.Name = "LblHp4";
            this.LblHp4.Size = new System.Drawing.Size(55, 15);
            this.LblHp4.TabIndex = 472;
            this.LblHp4.Text = "Press F1";
            this.LblHp4.Visible = false;
            // 
            // LblLocCode
            // 
            this.LblLocCode.AutoSize = true;
            this.LblLocCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblLocCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocCode.ForeColor = System.Drawing.Color.Black;
            this.LblLocCode.Location = new System.Drawing.Point(41, 12);
            this.LblLocCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocCode.Name = "LblLocCode";
            this.LblLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocCode.Size = new System.Drawing.Size(92, 15);
            this.LblLocCode.TabIndex = 471;
            this.LblLocCode.Text = "Location Code :";
            // 
            // button3
            // 
            this.button3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.button3.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button3.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button3.ForeColor = System.Drawing.Color.Black;
            this.button3.Location = new System.Drawing.Point(1028, 41);
            this.button3.Margin = new System.Windows.Forms.Padding(4);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(89, 25);
            this.button3.TabIndex = 492;
            this.button3.Text = "&Print";
            this.button3.UseVisualStyleBackColor = false;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationName.Location = new System.Drawing.Point(243, 13);
            this.TxtLocationName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocationName.MaxLength = 100;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationName.Size = new System.Drawing.Size(171, 21);
            this.TxtLocationName.TabIndex = 493;
            this.TxtLocationName.TabStop = false;
            this.TxtLocationName.Tag = "";
            // 
            // txtQty
            // 
            this.txtQty.BackColor = System.Drawing.Color.White;
            this.txtQty.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtQty.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 15.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtQty.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(128)))), ((int)(((byte)(0)))));
            this.txtQty.Location = new System.Drawing.Point(794, 10);
            this.txtQty.Margin = new System.Windows.Forms.Padding(4);
            this.txtQty.MaxLength = 100;
            this.txtQty.Multiline = true;
            this.txtQty.Name = "txtQty";
            this.txtQty.ReadOnly = true;
            this.txtQty.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtQty.Size = new System.Drawing.Size(117, 47);
            this.txtQty.TabIndex = 494;
            this.txtQty.TabStop = false;
            this.txtQty.Tag = "";
            this.txtQty.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(717, 13);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 495;
            this.label1.Text = "Invoice Qty :";
            // 
            // TxtItemcode
            // 
            this.TxtItemcode.BackColor = System.Drawing.Color.White;
            this.TxtItemcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemcode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemcode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemcode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemcode.Location = new System.Drawing.Point(362, 39);
            this.TxtItemcode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtItemcode.MaxLength = 100;
            this.TxtItemcode.Name = "TxtItemcode";
            this.TxtItemcode.ReadOnly = true;
            this.TxtItemcode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemcode.Size = new System.Drawing.Size(121, 21);
            this.TxtItemcode.TabIndex = 496;
            this.TxtItemcode.TabStop = false;
            this.TxtItemcode.Tag = "";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemName.Location = new System.Drawing.Point(482, 39);
            this.TxtItemName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtItemName.MaxLength = 100;
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemName.Size = new System.Drawing.Size(199, 21);
            this.TxtItemName.TabIndex = 497;
            this.TxtItemName.TabStop = false;
            this.TxtItemName.Tag = "";
            // 
            // TxtJobCardNo
            // 
            this.TxtJobCardNo.BackColor = System.Drawing.Color.White;
            this.TxtJobCardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtJobCardNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtJobCardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtJobCardNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtJobCardNo.Location = new System.Drawing.Point(139, 65);
            this.TxtJobCardNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtJobCardNo.MaxLength = 100;
            this.TxtJobCardNo.Name = "TxtJobCardNo";
            this.TxtJobCardNo.ReadOnly = true;
            this.TxtJobCardNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtJobCardNo.Size = new System.Drawing.Size(224, 21);
            this.TxtJobCardNo.TabIndex = 498;
            this.TxtJobCardNo.TabStop = false;
            this.TxtJobCardNo.Tag = "";
            this.TxtJobCardNo.DoubleClick += new System.EventHandler(this.TxtJobCardNo_DoubleClick);
            this.TxtJobCardNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtJobCardNo_KeyDown);
            this.TxtJobCardNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtJobCardNo_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label3.Cursor = System.Windows.Forms.Cursors.Default;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Black;
            this.label3.Location = new System.Drawing.Point(55, 67);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label3.Size = new System.Drawing.Size(78, 15);
            this.label3.TabIndex = 499;
            this.label3.Text = "JobCard No :";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(485, 15);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(39, 15);
            this.label6.TabIndex = 501;
            this.label6.Text = "Type :";
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Invoicewise",
            "JobCardwise"});
            this.CmbType.Location = new System.Drawing.Point(526, 13);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(155, 21);
            this.CmbType.TabIndex = 500;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // FrmInvoiceJobcardtrackRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1157, 559);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.CmbType);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.TxtJobCardNo);
            this.Controls.Add(this.TxtItemName);
            this.Controls.Add(this.TxtItemcode);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.txtQty);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.button3);
            this.Controls.Add(this.progressBar1);
            this.Controls.Add(this.TxtSLocationCode);
            this.Controls.Add(this.CmbExport);
            this.Controls.Add(this.button2);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.LblHp1);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.TxtSPartNo);
            this.Controls.Add(this.LblHp4);
            this.Controls.Add(this.LblLocCode);
            this.Controls.Add(this.GrdProdEntry);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmInvoiceJobcardtrackRpt";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Invoice Jobcard Tracking";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmProductionEntryRpt_FormClosing);
            this.FormClosed += new System.Windows.Forms.FormClosedEventHandler(this.FrmProductionEntryRpt_FormClosed);
            this.Load += new System.EventHandler(this.FrmProductionEntryRpt_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdProdEntry)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GrdProdEntry;
        private System.Windows.Forms.ProgressBar progressBar1;
        public System.Windows.Forms.TextBox TxtSLocationCode;
        public System.Windows.Forms.ComboBox CmbExport;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblHp1;
        public System.Windows.Forms.Label label2;
        public System.Windows.Forms.TextBox TxtSPartNo;
        private System.Windows.Forms.Label LblHp4;
        public System.Windows.Forms.Label LblLocCode;
        private C1.Win.C1FlexGrid.C1FlexGrid _POProEnt;
        private System.Windows.Forms.Button button3;
        public System.Windows.Forms.TextBox TxtLocationName;
        public System.Windows.Forms.TextBox txtQty;
        public System.Windows.Forms.Label label1;
        public System.Windows.Forms.TextBox TxtItemcode;
        public System.Windows.Forms.TextBox TxtItemName;
        public System.Windows.Forms.TextBox TxtJobCardNo;
        public System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.ComboBox CmbType;
    }
}