namespace SWOT_MFG
{
    partial class FrmProductionEntryRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProductionEntryRpt));
            this.GrdProdEntry = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.progressBar1 = new System.Windows.Forms.ProgressBar();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label5 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtSLocationCode = new System.Windows.Forms.TextBox();
            this.CmbExport = new System.Windows.Forms.ComboBox();
            this.button2 = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblHp3 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtSEmployee = new System.Windows.Forms.TextBox();
            this.LblHp1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtSPartNo = new System.Windows.Forms.TextBox();
            this.LblHp5 = new System.Windows.Forms.Label();
            this.LblHp4 = new System.Windows.Forms.Label();
            this.LblLocCode = new System.Windows.Forms.Label();
            this.LblJobCardNo = new System.Windows.Forms.Label();
            this.TxtSJobCardNo = new System.Windows.Forms.TextBox();
            this.button3 = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtSRetItemCode = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.GrdPrdRej = new C1.Win.C1FlexGrid.C1FlexGrid();
            ((System.ComponentModel.ISupportInitialize)(this.GrdProdEntry)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPrdRej)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdProdEntry
            // 
            this.GrdProdEntry.AllowEditing = false;
            this.GrdProdEntry.AllowFiltering = true;
            this.GrdProdEntry.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            this.GrdProdEntry.ColumnInfo = resources.GetString("GrdProdEntry.ColumnInfo");
            this.GrdProdEntry.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdProdEntry.Location = new System.Drawing.Point(6, 96);
            this.GrdProdEntry.Name = "GrdProdEntry";
            this.GrdProdEntry.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.GrdProdEntry.Rows.DefaultSize = 20;
            this.GrdProdEntry.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.AlwaysVisible;
            this.GrdProdEntry.Size = new System.Drawing.Size(1175, 434);
            this.GrdProdEntry.StyleInfo = resources.GetString("GrdProdEntry.StyleInfo");
            this.GrdProdEntry.TabIndex = 233;
            this.GrdProdEntry.AfterSort += new C1.Win.C1FlexGrid.SortColEventHandler(this.GrdProdEntry_AfterSort);
            this.GrdProdEntry.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdProdEntry_KeyDown);
            // 
            // progressBar1
            // 
            this.progressBar1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(255)))), ((int)(((byte)(255)))));
            this.progressBar1.ForeColor = System.Drawing.Color.Red;
            this.progressBar1.Location = new System.Drawing.Point(729, 42);
            this.progressBar1.Name = "progressBar1";
            this.progressBar1.Size = new System.Drawing.Size(133, 23);
            this.progressBar1.TabIndex = 491;
            this.progressBar1.Visible = false;
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(1039, 11);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 20);
            this.DTP2.TabIndex = 490;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(889, 12);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(19, 20);
            this.DTP1.TabIndex = 489;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(908, 13);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(56, 15);
            this.label5.TabIndex = 488;
            this.label5.Text = "To Date :";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(740, 14);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(71, 15);
            this.label6.TabIndex = 487;
            this.label6.Text = "From Date :";
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(964, 11);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(95, 21);
            this.TxtTo.TabIndex = 486;
            this.TxtTo.Tag = "";
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(813, 12);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(95, 21);
            this.TxtFrom.TabIndex = 485;
            this.TxtFrom.Tag = "";
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            // 
            // TxtSLocationCode
            // 
            this.TxtSLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtSLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSLocationCode.Location = new System.Drawing.Point(105, 13);
            this.TxtSLocationCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSLocationCode.MaxLength = 100;
            this.TxtSLocationCode.Name = "TxtSLocationCode";
            this.TxtSLocationCode.ReadOnly = true;
            this.TxtSLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSLocationCode.Size = new System.Drawing.Size(221, 21);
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
            this.CmbExport.Location = new System.Drawing.Point(1077, 11);
            this.CmbExport.Margin = new System.Windows.Forms.Padding(4);
            this.CmbExport.Name = "CmbExport";
            this.CmbExport.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbExport.Size = new System.Drawing.Size(90, 23);
            this.CmbExport.TabIndex = 483;
            this.CmbExport.Tag = "";
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.Black;
            this.button2.Location = new System.Drawing.Point(1079, 44);
            this.button2.Margin = new System.Windows.Forms.Padding(4);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(89, 25);
            this.button2.TabIndex = 482;
            this.button2.Text = "&Export";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.Black;
            this.button1.Location = new System.Drawing.Point(985, 44);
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
            this.BtnProcess.Location = new System.Drawing.Point(891, 44);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(90, 25);
            this.BtnProcess.TabIndex = 480;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblHp3
            // 
            this.LblHp3.AutoSize = true;
            this.LblHp3.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp3.ForeColor = System.Drawing.Color.Blue;
            this.LblHp3.Location = new System.Drawing.Point(329, 41);
            this.LblHp3.Name = "LblHp3";
            this.LblHp3.Size = new System.Drawing.Size(55, 15);
            this.LblHp3.TabIndex = 479;
            this.LblHp3.Text = "Press F1";
            this.LblHp3.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label4.Cursor = System.Windows.Forms.Cursors.Default;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Black;
            this.label4.Location = new System.Drawing.Point(33, 41);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label4.Size = new System.Drawing.Size(68, 15);
            this.label4.TabIndex = 478;
            this.label4.Text = "Employee :";
            // 
            // TxtSEmployee
            // 
            this.TxtSEmployee.BackColor = System.Drawing.Color.White;
            this.TxtSEmployee.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEmployee.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSEmployee.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSEmployee.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSEmployee.Location = new System.Drawing.Point(105, 39);
            this.TxtSEmployee.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSEmployee.MaxLength = 100;
            this.TxtSEmployee.Name = "TxtSEmployee";
            this.TxtSEmployee.ReadOnly = true;
            this.TxtSEmployee.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSEmployee.Size = new System.Drawing.Size(221, 21);
            this.TxtSEmployee.TabIndex = 477;
            this.TxtSEmployee.TabStop = false;
            this.TxtSEmployee.Tag = "";
            this.TxtSEmployee.DoubleClick += new System.EventHandler(this.TxtSEmployee_DoubleClick);
            this.TxtSEmployee.Enter += new System.EventHandler(this.TxtSEmployee_Enter);
            this.TxtSEmployee.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEmployee_KeyDown);
            this.TxtSEmployee.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEmployee_KeyPress);
            this.TxtSEmployee.Leave += new System.EventHandler(this.TxtSEmployee_Leave);
            // 
            // LblHp1
            // 
            this.LblHp1.AutoSize = true;
            this.LblHp1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHp1.Location = new System.Drawing.Point(679, 15);
            this.LblHp1.Name = "LblHp1";
            this.LblHp1.Size = new System.Drawing.Size(55, 15);
            this.LblHp1.TabIndex = 476;
            this.LblHp1.Text = "Press F1";
            this.LblHp1.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(389, 14);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(69, 15);
            this.label2.TabIndex = 475;
            this.label2.Text = "Item Code :";
            // 
            // TxtSPartNo
            // 
            this.TxtSPartNo.BackColor = System.Drawing.Color.White;
            this.TxtSPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSPartNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSPartNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSPartNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSPartNo.Location = new System.Drawing.Point(458, 13);
            this.TxtSPartNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSPartNo.MaxLength = 100;
            this.TxtSPartNo.Name = "TxtSPartNo";
            this.TxtSPartNo.ReadOnly = true;
            this.TxtSPartNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSPartNo.Size = new System.Drawing.Size(219, 21);
            this.TxtSPartNo.TabIndex = 474;
            this.TxtSPartNo.TabStop = false;
            this.TxtSPartNo.Tag = "";
            this.TxtSPartNo.DoubleClick += new System.EventHandler(this.TxtSPartNo_DoubleClick);
            this.TxtSPartNo.Enter += new System.EventHandler(this.TxtSPartNo_Enter);
            this.TxtSPartNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSPartNo_KeyDown);
            this.TxtSPartNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSPartNo_KeyPress);
            this.TxtSPartNo.Leave += new System.EventHandler(this.TxtSPartNo_Leave);
            // 
            // LblHp5
            // 
            this.LblHp5.AutoSize = true;
            this.LblHp5.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp5.ForeColor = System.Drawing.Color.Blue;
            this.LblHp5.Location = new System.Drawing.Point(677, 44);
            this.LblHp5.Name = "LblHp5";
            this.LblHp5.Size = new System.Drawing.Size(55, 15);
            this.LblHp5.TabIndex = 473;
            this.LblHp5.Text = "Press F1";
            this.LblHp5.Visible = false;
            // 
            // LblHp4
            // 
            this.LblHp4.AutoSize = true;
            this.LblHp4.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp4.ForeColor = System.Drawing.Color.Blue;
            this.LblHp4.Location = new System.Drawing.Point(328, 15);
            this.LblHp4.Name = "LblHp4";
            this.LblHp4.Size = new System.Drawing.Size(55, 15);
            this.LblHp4.TabIndex = 472;
            this.LblHp4.Text = "Press F1";
            this.LblHp4.Visible = false;
            // 
            // LblLocCode
            // 
            this.LblLocCode.AutoSize = true;
            this.LblLocCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblLocCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocCode.ForeColor = System.Drawing.Color.Black;
            this.LblLocCode.Location = new System.Drawing.Point(9, 12);
            this.LblLocCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocCode.Name = "LblLocCode";
            this.LblLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocCode.Size = new System.Drawing.Size(92, 15);
            this.LblLocCode.TabIndex = 471;
            this.LblLocCode.Text = "Location Code :";
            // 
            // LblJobCardNo
            // 
            this.LblJobCardNo.AutoSize = true;
            this.LblJobCardNo.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblJobCardNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblJobCardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblJobCardNo.ForeColor = System.Drawing.Color.Black;
            this.LblJobCardNo.Location = new System.Drawing.Point(378, 43);
            this.LblJobCardNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblJobCardNo.Name = "LblJobCardNo";
            this.LblJobCardNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblJobCardNo.Size = new System.Drawing.Size(78, 15);
            this.LblJobCardNo.TabIndex = 470;
            this.LblJobCardNo.Text = "JobCard No :";
            // 
            // TxtSJobCardNo
            // 
            this.TxtSJobCardNo.BackColor = System.Drawing.Color.White;
            this.TxtSJobCardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSJobCardNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSJobCardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSJobCardNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSJobCardNo.Location = new System.Drawing.Point(456, 42);
            this.TxtSJobCardNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSJobCardNo.MaxLength = 100;
            this.TxtSJobCardNo.Name = "TxtSJobCardNo";
            this.TxtSJobCardNo.ReadOnly = true;
            this.TxtSJobCardNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSJobCardNo.Size = new System.Drawing.Size(221, 21);
            this.TxtSJobCardNo.TabIndex = 469;
            this.TxtSJobCardNo.TabStop = false;
            this.TxtSJobCardNo.Tag = "";
            this.TxtSJobCardNo.DoubleClick += new System.EventHandler(this.TxtSJobCardNo_DoubleClick);
            this.TxtSJobCardNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSJobCardNo_KeyDown);
            this.TxtSJobCardNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSJobCardNo_KeyPress);
            this.TxtSJobCardNo.Leave += new System.EventHandler(this.TxtSJobCardNo_Leave);
            // 
            // button3
            // 
            this.button3.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.button3.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button3.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button3.ForeColor = System.Drawing.Color.Black;
            this.button3.Location = new System.Drawing.Point(1078, 10);
            this.button3.Margin = new System.Windows.Forms.Padding(4);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(90, 25);
            this.button3.TabIndex = 492;
            this.button3.Text = "&Print";
            this.button3.UseVisualStyleBackColor = false;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(16, 67);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(85, 15);
            this.label1.TabIndex = 494;
            this.label1.Text = "RetItemCode :";
            // 
            // TxtSRetItemCode
            // 
            this.TxtSRetItemCode.BackColor = System.Drawing.Color.White;
            this.TxtSRetItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSRetItemCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSRetItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSRetItemCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSRetItemCode.Location = new System.Drawing.Point(105, 65);
            this.TxtSRetItemCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSRetItemCode.MaxLength = 100;
            this.TxtSRetItemCode.Name = "TxtSRetItemCode";
            this.TxtSRetItemCode.ReadOnly = true;
            this.TxtSRetItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSRetItemCode.Size = new System.Drawing.Size(221, 21);
            this.TxtSRetItemCode.TabIndex = 493;
            this.TxtSRetItemCode.TabStop = false;
            this.TxtSRetItemCode.Tag = "";
            this.TxtSRetItemCode.DoubleClick += new System.EventHandler(this.TxtSRetItemCode_DoubleClick);
            this.TxtSRetItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSRetItemCode_KeyDown);
            this.TxtSRetItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSRetItemCode_KeyPress);
            this.TxtSRetItemCode.Leave += new System.EventHandler(this.TxtSRetItemCode_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(334, 67);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(55, 15);
            this.label3.TabIndex = 495;
            this.label3.Text = "Press F1";
            this.label3.Visible = false;
            // 
            // GrdPrdRej
            // 
            this.GrdPrdRej.AllowEditing = false;
            this.GrdPrdRej.BackColor = System.Drawing.Color.White;
            this.GrdPrdRej.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdPrdRej.ColumnInfo = resources.GetString("GrdPrdRej.ColumnInfo");
            this.GrdPrdRej.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdPrdRej.ForeColor = System.Drawing.Color.Black;
            this.GrdPrdRej.Location = new System.Drawing.Point(434, 163);
            this.GrdPrdRej.Name = "GrdPrdRej";
            this.GrdPrdRej.Rows.Count = 1;
            this.GrdPrdRej.Rows.DefaultSize = 20;
            this.GrdPrdRej.Size = new System.Drawing.Size(316, 203);
            this.GrdPrdRej.StyleInfo = resources.GetString("GrdPrdRej.StyleInfo");
            this.GrdPrdRej.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdPrdRej.TabIndex = 496;
            this.GrdPrdRej.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdPrdRej_KeyDown);
            // 
            // FrmProductionEntryRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1185, 529);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtSRetItemCode);
            this.Controls.Add(this.button3);
            this.Controls.Add(this.progressBar1);
            this.Controls.Add(this.DTP2);
            this.Controls.Add(this.DTP1);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.TxtSLocationCode);
            this.Controls.Add(this.CmbExport);
            this.Controls.Add(this.button2);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.LblHp3);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.TxtSEmployee);
            this.Controls.Add(this.LblHp1);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.TxtSPartNo);
            this.Controls.Add(this.LblHp5);
            this.Controls.Add(this.LblHp4);
            this.Controls.Add(this.LblLocCode);
            this.Controls.Add(this.LblJobCardNo);
            this.Controls.Add(this.TxtSJobCardNo);
            this.Controls.Add(this.GrdProdEntry);
            this.Controls.Add(this.GrdPrdRej);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProductionEntryRpt";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Operator Wise Production";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmProductionEntryRpt_FormClosing);
            this.FormClosed += new System.Windows.Forms.FormClosedEventHandler(this.FrmProductionEntryRpt_FormClosed);
            this.Load += new System.EventHandler(this.FrmProductionEntryRpt_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdProdEntry)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPrdRej)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GrdProdEntry;
        private System.Windows.Forms.ProgressBar progressBar1;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        public System.Windows.Forms.TextBox TxtSLocationCode;
        public System.Windows.Forms.ComboBox CmbExport;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblHp3;
        public System.Windows.Forms.Label label4;
        public System.Windows.Forms.TextBox TxtSEmployee;
        private System.Windows.Forms.Label LblHp1;
        public System.Windows.Forms.Label label2;
        public System.Windows.Forms.TextBox TxtSPartNo;
        private System.Windows.Forms.Label LblHp5;
        private System.Windows.Forms.Label LblHp4;
        public System.Windows.Forms.Label LblLocCode;
        public System.Windows.Forms.Label LblJobCardNo;
        public System.Windows.Forms.TextBox TxtSJobCardNo;
        private C1.Win.C1FlexGrid.C1FlexGrid _POProEnt;
        private System.Windows.Forms.Button button3;
        public System.Windows.Forms.Label label1;
        public System.Windows.Forms.TextBox TxtSRetItemCode;
        private System.Windows.Forms.Label label3;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdPrdRej;
    }
}