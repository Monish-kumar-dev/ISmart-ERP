namespace SWOT_MFG
{
    partial class FrmBatchNo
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBatchNo));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtDate = new System.Windows.Forms.TextBox();
            this.TxtQuantity = new System.Windows.Forms.TextBox();
            this.LblQuantity = new System.Windows.Forms.Label();
            this.LblDate = new System.Windows.Forms.Label();
            this.CmbShift = new System.Windows.Forms.ComboBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblShift = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtBatchNo = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblItemCode = new System.Windows.Forms.Label();
            this.LblBatchNo = new System.Windows.Forms.Label();
            this.LblLocationcode = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.TxtEdBatchNo = new System.Windows.Forms.TextBox();
            this.LblEdBatchNo = new System.Windows.Forms.Label();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.FlxGrdBatchNo = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Btnget = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.label7 = new System.Windows.Forms.Label();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.Edit.SuspendLayout();
            this.groupBox3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatchNo)).BeginInit();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.Edit);
            this.tabControl1.Location = new System.Drawing.Point(0, -2);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(655, 255);
            this.tabControl1.TabIndex = 0;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.groupBox2);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(647, 229);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.groupBox2.Controls.Add(this.BtnCancel);
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Location = new System.Drawing.Point(0, 164);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(644, 62);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(333, 16);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 256;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(230, 16);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 255;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtDate);
            this.groupBox1.Controls.Add(this.TxtQuantity);
            this.groupBox1.Controls.Add(this.LblQuantity);
            this.groupBox1.Controls.Add(this.LblDate);
            this.groupBox1.Controls.Add(this.CmbShift);
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.LblS1);
            this.groupBox1.Controls.Add(this.LblShift);
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Controls.Add(this.TxtBatchNo);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Controls.Add(this.LblItemCode);
            this.groupBox1.Controls.Add(this.LblBatchNo);
            this.groupBox1.Controls.Add(this.LblLocationcode);
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(644, 158);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Tag = "Batch No";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(377, 69);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(12, 15);
            this.label5.TabIndex = 268;
            this.label5.Text = "*";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(375, 15);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 267;
            this.label3.Text = "*";
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(221, 122);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 20);
            this.DTP1.TabIndex = 262;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(245, 123);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 266;
            this.label2.Text = "*";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(245, 95);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 265;
            this.label1.Text = "*";
            // 
            // TxtDate
            // 
            this.TxtDate.Location = new System.Drawing.Point(118, 122);
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(106, 20);
            this.TxtDate.TabIndex = 258;
            this.TxtDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDate_KeyPress);
            // 
            // TxtQuantity
            // 
            this.TxtQuantity.Location = new System.Drawing.Point(504, 69);
            this.TxtQuantity.Name = "TxtQuantity";
            this.TxtQuantity.Size = new System.Drawing.Size(95, 20);
            this.TxtQuantity.TabIndex = 264;
            this.TxtQuantity.Visible = false;
            // 
            // LblQuantity
            // 
            this.LblQuantity.AutoSize = true;
            this.LblQuantity.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblQuantity.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblQuantity.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblQuantity.ForeColor = System.Drawing.Color.Black;
            this.LblQuantity.Location = new System.Drawing.Point(440, 70);
            this.LblQuantity.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblQuantity.Name = "LblQuantity";
            this.LblQuantity.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblQuantity.Size = new System.Drawing.Size(57, 15);
            this.LblQuantity.TabIndex = 263;
            this.LblQuantity.Text = "Quantity :";
            this.LblQuantity.Visible = false;
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblDate.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Black;
            this.LblDate.Location = new System.Drawing.Point(38, 123);
            this.LblDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblDate.Name = "LblDate";
            this.LblDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblDate.Size = new System.Drawing.Size(73, 15);
            this.LblDate.TabIndex = 261;
            this.LblDate.Text = "Batch Date :";
            // 
            // CmbShift
            // 
            this.CmbShift.FormattingEnabled = true;
            this.CmbShift.Location = new System.Drawing.Point(118, 95);
            this.CmbShift.Name = "CmbShift";
            this.CmbShift.Size = new System.Drawing.Size(121, 21);
            this.CmbShift.TabIndex = 260;
            this.CmbShift.Enter += new System.EventHandler(this.CmbShift_Enter);
            this.CmbShift.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbShift_KeyDown);
            this.CmbShift.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbShift_KeyPress);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.Location = new System.Drawing.Point(217, 42);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(113, 20);
            this.TxtAccYear.TabIndex = 259;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(385, 68);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(54, 15);
            this.label4.TabIndex = 258;
            this.label4.Text = "Fress F1";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(386, 13);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(54, 15);
            this.LblS1.TabIndex = 257;
            this.LblS1.Text = "Fress F1";
            // 
            // LblShift
            // 
            this.LblShift.AutoSize = true;
            this.LblShift.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblShift.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblShift.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblShift.ForeColor = System.Drawing.Color.Black;
            this.LblShift.Location = new System.Drawing.Point(74, 96);
            this.LblShift.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblShift.Name = "LblShift";
            this.LblShift.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblShift.Size = new System.Drawing.Size(37, 15);
            this.LblShift.TabIndex = 252;
            this.LblShift.Text = "Shift :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.Location = new System.Drawing.Point(217, 69);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.Size = new System.Drawing.Size(156, 20);
            this.TxtItemName.TabIndex = 251;
            this.TxtItemName.TextChanged += new System.EventHandler(this.textBox4_TextChanged);
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.Location = new System.Drawing.Point(118, 69);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.Size = new System.Drawing.Size(100, 20);
            this.TxtItemCode.TabIndex = 250;
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // TxtBatchNo
            // 
            this.TxtBatchNo.Location = new System.Drawing.Point(118, 42);
            this.TxtBatchNo.Name = "TxtBatchNo";
            this.TxtBatchNo.Size = new System.Drawing.Size(100, 20);
            this.TxtBatchNo.TabIndex = 249;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.Location = new System.Drawing.Point(217, 15);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(156, 20);
            this.TxtLocationName.TabIndex = 248;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.Location = new System.Drawing.Point(118, 15);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(100, 20);
            this.TxtLocationCode.TabIndex = 247;
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // LblItemCode
            // 
            this.LblItemCode.AutoSize = true;
            this.LblItemCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblItemCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItemCode.ForeColor = System.Drawing.Color.Black;
            this.LblItemCode.Location = new System.Drawing.Point(42, 70);
            this.LblItemCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblItemCode.Name = "LblItemCode";
            this.LblItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblItemCode.Size = new System.Drawing.Size(69, 15);
            this.LblItemCode.TabIndex = 246;
            this.LblItemCode.Text = "Item Code :";
            // 
            // LblBatchNo
            // 
            this.LblBatchNo.AutoSize = true;
            this.LblBatchNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblBatchNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblBatchNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblBatchNo.ForeColor = System.Drawing.Color.Black;
            this.LblBatchNo.Location = new System.Drawing.Point(48, 43);
            this.LblBatchNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblBatchNo.Name = "LblBatchNo";
            this.LblBatchNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblBatchNo.Size = new System.Drawing.Size(63, 15);
            this.LblBatchNo.TabIndex = 245;
            this.LblBatchNo.Text = "Batch No :";
            // 
            // LblLocationcode
            // 
            this.LblLocationcode.AutoSize = true;
            this.LblLocationcode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblLocationcode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocationcode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocationcode.ForeColor = System.Drawing.Color.Black;
            this.LblLocationcode.Location = new System.Drawing.Point(19, 16);
            this.LblLocationcode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocationcode.Name = "LblLocationcode";
            this.LblLocationcode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocationcode.Size = new System.Drawing.Size(92, 15);
            this.LblLocationcode.TabIndex = 244;
            this.LblLocationcode.Text = "Location Code :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.TxtEdBatchNo);
            this.Edit.Controls.Add(this.LblEdBatchNo);
            this.Edit.Controls.Add(this.groupBox3);
            this.Edit.Controls.Add(this.Btnget);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.label7);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(647, 229);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // TxtEdBatchNo
            // 
            this.TxtEdBatchNo.Location = new System.Drawing.Point(147, 15);
            this.TxtEdBatchNo.Name = "TxtEdBatchNo";
            this.TxtEdBatchNo.Size = new System.Drawing.Size(100, 20);
            this.TxtEdBatchNo.TabIndex = 266;
            this.TxtEdBatchNo.DoubleClick += new System.EventHandler(this.TxtEdBatchNo_DoubleClick);
            this.TxtEdBatchNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEdBatchNo_KeyDown);
            this.TxtEdBatchNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEdBatchNo_KeyPress);
            // 
            // LblEdBatchNo
            // 
            this.LblEdBatchNo.AutoSize = true;
            this.LblEdBatchNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblEdBatchNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblEdBatchNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEdBatchNo.ForeColor = System.Drawing.Color.Black;
            this.LblEdBatchNo.Location = new System.Drawing.Point(77, 15);
            this.LblEdBatchNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEdBatchNo.Name = "LblEdBatchNo";
            this.LblEdBatchNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblEdBatchNo.Size = new System.Drawing.Size(63, 15);
            this.LblEdBatchNo.TabIndex = 265;
            this.LblEdBatchNo.Text = "Batch No :";
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.FlxGrdBatchNo);
            this.groupBox3.Location = new System.Drawing.Point(6, 46);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(634, 177);
            this.groupBox3.TabIndex = 264;
            this.groupBox3.TabStop = false;
            // 
            // FlxGrdBatchNo
            // 
            this.FlxGrdBatchNo.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Rows;
            this.FlxGrdBatchNo.AutoGenerateColumns = false;
            this.FlxGrdBatchNo.ColumnInfo = resources.GetString("FlxGrdBatchNo.ColumnInfo");
            this.FlxGrdBatchNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdBatchNo.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdBatchNo.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdBatchNo.Location = new System.Drawing.Point(42, 13);
            this.FlxGrdBatchNo.Name = "FlxGrdBatchNo";
            this.FlxGrdBatchNo.Rows.Count = 2;
            this.FlxGrdBatchNo.Rows.DefaultSize = 20;
            this.FlxGrdBatchNo.Size = new System.Drawing.Size(536, 158);
            this.FlxGrdBatchNo.StyleInfo = resources.GetString("FlxGrdBatchNo.StyleInfo");
            this.FlxGrdBatchNo.TabIndex = 9;
            this.FlxGrdBatchNo.Tag = "";
            this.FlxGrdBatchNo.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxGrdBatchNo_MouseClick);
            // 
            // Btnget
            // 
            this.Btnget.BackColor = System.Drawing.Color.White;
            this.Btnget.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnget.BackgroundImage")));
            this.Btnget.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnget.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnget.ForeColor = System.Drawing.Color.White;
            this.Btnget.Location = new System.Drawing.Point(315, 6);
            this.Btnget.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.Btnget.Name = "Btnget";
            this.Btnget.Size = new System.Drawing.Size(68, 34);
            this.Btnget.TabIndex = 263;
            this.Btnget.Text = "Get";
            this.Btnget.UseVisualStyleBackColor = false;
            this.Btnget.Click += new System.EventHandler(this.Btnget_Click);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(393, 6);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(97, 34);
            this.BtnShowAll.TabIndex = 262;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(253, 15);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(54, 15);
            this.label7.TabIndex = 261;
            this.label7.Text = "Fress F1";
            // 
            // FrmBatchNo
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(657, 257);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmBatchNo";
            this.Tag = "BatchNo Generation";
            this.Text = "Batch No Generation";
            this.Load += new System.EventHandler(this.FrmBatchNo_Load);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            this.groupBox3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatchNo)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.TextBox TxtBatchNo;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        public System.Windows.Forms.Label LblItemCode;
        public System.Windows.Forms.Label LblBatchNo;
        public System.Windows.Forms.Label LblLocationcode;
        public System.Windows.Forms.Label LblShift;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.ComboBox CmbShift;
        private System.Windows.Forms.DateTimePicker DTP1;
        public System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.TextBox TxtQuantity;
        public System.Windows.Forms.Label LblQuantity;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Button Btnget;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.GroupBox groupBox3;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdBatchNo;
        private System.Windows.Forms.TextBox TxtDate;
        private System.Windows.Forms.TextBox TxtEdBatchNo;
        public System.Windows.Forms.Label LblEdBatchNo;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label4;

    }
}