namespace SWOT_MFG
{
    partial class Frmconfirmation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Frmconfirmation));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblDate = new System.Windows.Forms.Label();
            this.TxtDoJ = new System.Windows.Forms.TextBox();
            this.TxtEntryDt = new System.Windows.Forms.TextBox();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtAppDt = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtAddress = new System.Windows.Forms.TextBox();
            this.TxtEmpName = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.LblItemCode = new System.Windows.Forms.Label();
            this.LblBatchNo = new System.Windows.Forms.Label();
            this.LblLocationcode = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.TxtEntry1 = new System.Windows.Forms.TextBox();
            this.LblEdBatchNo = new System.Windows.Forms.Label();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.FlxGrdBatch = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Btnget = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.label7 = new System.Windows.Forms.Label();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.Edit.SuspendLayout();
            this.groupBox3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatch)).BeginInit();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.Edit);
            this.tabControl1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tabControl1.Location = new System.Drawing.Point(1, -1);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(635, 252);
            this.tabControl1.TabIndex = 1;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.groupBox2);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 25);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(627, 223);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.groupBox2.Controls.Add(this.BtnCancel);
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Location = new System.Drawing.Point(6, 178);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(607, 45);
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
            this.BtnCancel.Location = new System.Drawing.Point(305, 13);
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
            this.BtnSubmit.Location = new System.Drawing.Point(199, 13);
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
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.dateTimePicker2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.LblDate);
            this.groupBox1.Controls.Add(this.TxtDoJ);
            this.groupBox1.Controls.Add(this.TxtEntryDt);
            this.groupBox1.Controls.Add(this.dateTimePicker1);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.TxtAppDt);
            this.groupBox1.Controls.Add(this.LblS1);
            this.groupBox1.Controls.Add(this.TxtAddress);
            this.groupBox1.Controls.Add(this.TxtEmpName);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.LblItemCode);
            this.groupBox1.Controls.Add(this.LblBatchNo);
            this.groupBox1.Controls.Add(this.LblLocationcode);
            this.groupBox1.Location = new System.Drawing.Point(7, 6);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(619, 217);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Tag = "Batch No";
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.Location = new System.Drawing.Point(216, 21);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(100, 22);
            this.TxtAccYear.TabIndex = 274;
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(524, 48);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(18, 22);
            this.dateTimePicker2.TabIndex = 273;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(328, 50);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(103, 16);
            this.label1.TabIndex = 272;
            this.label1.Text = "Date of Joining :";
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(197, 100);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 22);
            this.DTP1.TabIndex = 262;
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblDate.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Black;
            this.LblDate.Location = new System.Drawing.Point(40, 99);
            this.LblDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblDate.Name = "LblDate";
            this.LblDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblDate.Size = new System.Drawing.Size(74, 16);
            this.LblDate.TabIndex = 261;
            this.LblDate.Text = "Enrty date :";
            // 
            // TxtDoJ
            // 
            this.TxtDoJ.Location = new System.Drawing.Point(436, 49);
            this.TxtDoJ.Name = "TxtDoJ";
            this.TxtDoJ.Size = new System.Drawing.Size(105, 22);
            this.TxtDoJ.TabIndex = 271;
            this.TxtDoJ.TextChanged += new System.EventHandler(this.TxtDoJ_TextChanged);
            // 
            // TxtEntryDt
            // 
            this.TxtEntryDt.Location = new System.Drawing.Point(116, 100);
            this.TxtEntryDt.Name = "TxtEntryDt";
            this.TxtEntryDt.Size = new System.Drawing.Size(94, 22);
            this.TxtEntryDt.TabIndex = 258;
            this.TxtEntryDt.TextChanged += new System.EventHandler(this.TxtDate_TextChanged);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(523, 21);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(18, 22);
            this.dateTimePicker1.TabIndex = 270;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label6.Cursor = System.Windows.Forms.Cursors.Default;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Black;
            this.label6.Location = new System.Drawing.Point(318, 22);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label6.Size = new System.Drawing.Size(113, 16);
            this.label6.TabIndex = 269;
            this.label6.Text = "Application Date :";
            this.label6.Click += new System.EventHandler(this.label6_Click);
            // 
            // TxtAppDt
            // 
            this.TxtAppDt.Location = new System.Drawing.Point(436, 20);
            this.TxtAppDt.Name = "TxtAppDt";
            this.TxtAppDt.Size = new System.Drawing.Size(104, 22);
            this.TxtAppDt.TabIndex = 259;
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(337, 108);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(54, 15);
            this.LblS1.TabIndex = 257;
            this.LblS1.Text = "Fress F1";
            // 
            // TxtAddress
            // 
            this.TxtAddress.Location = new System.Drawing.Point(117, 72);
            this.TxtAddress.Name = "TxtAddress";
            this.TxtAddress.Size = new System.Drawing.Size(197, 22);
            this.TxtAddress.TabIndex = 250;
            // 
            // TxtEmpName
            // 
            this.TxtEmpName.Location = new System.Drawing.Point(117, 46);
            this.TxtEmpName.Name = "TxtEmpName";
            this.TxtEmpName.Size = new System.Drawing.Size(198, 22);
            this.TxtEmpName.TabIndex = 249;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.Location = new System.Drawing.Point(117, 21);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.Size = new System.Drawing.Size(100, 22);
            this.TxtEntryNo.TabIndex = 247;
            // 
            // LblItemCode
            // 
            this.LblItemCode.AutoSize = true;
            this.LblItemCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblItemCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItemCode.ForeColor = System.Drawing.Color.Black;
            this.LblItemCode.Location = new System.Drawing.Point(52, 73);
            this.LblItemCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblItemCode.Name = "LblItemCode";
            this.LblItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblItemCode.Size = new System.Drawing.Size(65, 16);
            this.LblItemCode.TabIndex = 246;
            this.LblItemCode.Text = "Address :";
            // 
            // LblBatchNo
            // 
            this.LblBatchNo.AutoSize = true;
            this.LblBatchNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblBatchNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblBatchNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblBatchNo.ForeColor = System.Drawing.Color.Black;
            this.LblBatchNo.Location = new System.Drawing.Point(0, 52);
            this.LblBatchNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblBatchNo.Name = "LblBatchNo";
            this.LblBatchNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblBatchNo.Size = new System.Drawing.Size(116, 16);
            this.LblBatchNo.TabIndex = 245;
            this.LblBatchNo.Text = "Employee Name :";
            // 
            // LblLocationcode
            // 
            this.LblLocationcode.AutoSize = true;
            this.LblLocationcode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblLocationcode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocationcode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocationcode.ForeColor = System.Drawing.Color.Black;
            this.LblLocationcode.Location = new System.Drawing.Point(50, 26);
            this.LblLocationcode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocationcode.Name = "LblLocationcode";
            this.LblLocationcode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocationcode.Size = new System.Drawing.Size(62, 16);
            this.LblLocationcode.TabIndex = 244;
            this.LblLocationcode.Text = "EntryNo :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.TxtEntry1);
            this.Edit.Controls.Add(this.LblEdBatchNo);
            this.Edit.Controls.Add(this.groupBox3);
            this.Edit.Controls.Add(this.Btnget);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.label7);
            this.Edit.Location = new System.Drawing.Point(4, 25);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(627, 223);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // TxtEntry1
            // 
            this.TxtEntry1.Location = new System.Drawing.Point(109, 17);
            this.TxtEntry1.Name = "TxtEntry1";
            this.TxtEntry1.Size = new System.Drawing.Size(137, 22);
            this.TxtEntry1.TabIndex = 266;
            this.TxtEntry1.DoubleClick += new System.EventHandler(this.TxtEntry1_DoubleClick);
            // 
            // LblEdBatchNo
            // 
            this.LblEdBatchNo.AutoSize = true;
            this.LblEdBatchNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblEdBatchNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblEdBatchNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEdBatchNo.ForeColor = System.Drawing.Color.Black;
            this.LblEdBatchNo.Location = new System.Drawing.Point(45, 21);
            this.LblEdBatchNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEdBatchNo.Name = "LblEdBatchNo";
            this.LblEdBatchNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblEdBatchNo.Size = new System.Drawing.Size(65, 16);
            this.LblEdBatchNo.TabIndex = 265;
            this.LblEdBatchNo.Text = "Entry No :";
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.FlxGrdBatch);
            this.groupBox3.Location = new System.Drawing.Point(6, 46);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(618, 178);
            this.groupBox3.TabIndex = 264;
            this.groupBox3.TabStop = false;
            // 
            // FlxGrdBatch
            // 
            this.FlxGrdBatch.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Rows;
            this.FlxGrdBatch.AutoGenerateColumns = false;
            this.FlxGrdBatch.ColumnInfo = resources.GetString("FlxGrdBatch.ColumnInfo");
            this.FlxGrdBatch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdBatch.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdBatch.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdBatch.Location = new System.Drawing.Point(42, 13);
            this.FlxGrdBatch.Name = "FlxGrdBatch";
            this.FlxGrdBatch.Rows.Count = 2;
            this.FlxGrdBatch.Rows.DefaultSize = 20;
            this.FlxGrdBatch.Size = new System.Drawing.Size(536, 157);
            this.FlxGrdBatch.StyleInfo = resources.GetString("FlxGrdBatch.StyleInfo");
            this.FlxGrdBatch.TabIndex = 9;
            this.FlxGrdBatch.Tag = "";
            this.FlxGrdBatch.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxGrdBatchNo_MouseClick);
            // 
            // Btnget
            // 
            this.Btnget.BackColor = System.Drawing.Color.White;
            this.Btnget.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnget.BackgroundImage")));
            this.Btnget.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnget.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnget.ForeColor = System.Drawing.Color.White;
            this.Btnget.Location = new System.Drawing.Point(350, 9);
            this.Btnget.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.Btnget.Name = "Btnget";
            this.Btnget.Size = new System.Drawing.Size(97, 34);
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
            this.BtnShowAll.Location = new System.Drawing.Point(457, 9);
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
            this.label7.Location = new System.Drawing.Point(253, 19);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(54, 15);
            this.label7.TabIndex = 261;
            this.label7.Text = "Fress F1";
            // 
            // Frmconfirmation
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(643, 252);
            this.Controls.Add(this.tabControl1);
            this.Name = "Frmconfirmation";
            this.Tag = "Confirmation Letter";
            this.Text = "Confirmation Letter";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.Frmconfirmation_FormClosing);
            this.Load += new System.EventHandler(this.Frmconfirmation_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Frmconfirmation_KeyPress);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            this.groupBox3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatch)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtEntryDt;
        public System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.TextBox TxtAppDt;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TextBox TxtAddress;
        private System.Windows.Forms.TextBox TxtEmpName;
        private System.Windows.Forms.TextBox TxtEntryNo;
        public System.Windows.Forms.Label LblItemCode;
        public System.Windows.Forms.Label LblBatchNo;
        public System.Windows.Forms.Label LblLocationcode;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.TextBox TxtEntry1;
        public System.Windows.Forms.Label LblEdBatchNo;
        private System.Windows.Forms.GroupBox groupBox3;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdBatch;
        private System.Windows.Forms.Button Btnget;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label label7;
        public System.Windows.Forms.Label label6;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        public System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtDoJ;
        private System.Windows.Forms.TextBox TxtAccYear;
    }
}