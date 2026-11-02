namespace SWOT_MFG
{
    partial class FrmJoining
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmJoining));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.TxtCMpadd = new System.Windows.Forms.TextBox();
            this.TxtCmpNm = new System.Windows.Forms.TextBox();
            this.TXtOrderDt = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.TxtName = new System.Windows.Forms.TextBox();
            this.TxtPst = new System.Windows.Forms.TextBox();
            this.TxtDesignation = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.TxtAdd = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtEmpName = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.TxtDate = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.LblItemCode = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtjoinDt = new System.Windows.Forms.TextBox();
            this.LblDate = new System.Windows.Forms.Label();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.TxtNo = new System.Windows.Forms.TextBox();
            this.LblBatchNo = new System.Windows.Forms.Label();
            this.LblLocationcode = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.FlxGrdoffer = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtEntry1 = new System.Windows.Forms.TextBox();
            this.LblEdBatchNo = new System.Windows.Forms.Label();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.label7 = new System.Windows.Forms.Label();
            this.Btnget = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdoffer)).BeginInit();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.Edit);
            this.tabControl1.Location = new System.Drawing.Point(2, 2);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(677, 334);
            this.tabControl1.TabIndex = 4;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(669, 308);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.groupBox2);
            this.groupBox1.Controls.Add(this.dateTimePicker1);
            this.groupBox1.Controls.Add(this.TxtCMpadd);
            this.groupBox1.Controls.Add(this.TxtCmpNm);
            this.groupBox1.Controls.Add(this.TXtOrderDt);
            this.groupBox1.Controls.Add(this.label10);
            this.groupBox1.Controls.Add(this.label11);
            this.groupBox1.Controls.Add(this.TxtName);
            this.groupBox1.Controls.Add(this.TxtPst);
            this.groupBox1.Controls.Add(this.TxtDesignation);
            this.groupBox1.Controls.Add(this.label9);
            this.groupBox1.Controls.Add(this.TxtAdd);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.TxtEmpName);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.dateTimePicker2);
            this.groupBox1.Controls.Add(this.TxtDate);
            this.groupBox1.Controls.Add(this.label8);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.LblItemCode);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtjoinDt);
            this.groupBox1.Controls.Add(this.LblDate);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.TxtNo);
            this.groupBox1.Controls.Add(this.LblBatchNo);
            this.groupBox1.Controls.Add(this.LblLocationcode);
            this.groupBox1.Location = new System.Drawing.Point(5, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(668, 316);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Tag = "Batch No";
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.Location = new System.Drawing.Point(241, 24);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(112, 20);
            this.TxtAccYear.TabIndex = 296;
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.groupBox2.Controls.Add(this.BtnCancel);
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Location = new System.Drawing.Point(4, 257);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(658, 42);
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
            this.BtnCancel.Location = new System.Drawing.Point(326, 4);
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
            this.BtnSubmit.Location = new System.Drawing.Point(220, 5);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 255;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(548, 77);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(18, 20);
            this.dateTimePicker1.TabIndex = 295;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // TxtCMpadd
            // 
            this.TxtCMpadd.Location = new System.Drawing.Point(140, 205);
            this.TxtCMpadd.Name = "TxtCMpadd";
            this.TxtCMpadd.Size = new System.Drawing.Size(211, 20);
            this.TxtCMpadd.TabIndex = 292;
            // 
            // TxtCmpNm
            // 
            this.TxtCmpNm.Location = new System.Drawing.Point(141, 179);
            this.TxtCmpNm.Name = "TxtCmpNm";
            this.TxtCmpNm.Size = new System.Drawing.Size(211, 20);
            this.TxtCmpNm.TabIndex = 288;
            // 
            // TXtOrderDt
            // 
            this.TXtOrderDt.Location = new System.Drawing.Point(486, 77);
            this.TXtOrderDt.Name = "TXtOrderDt";
            this.TXtOrderDt.Size = new System.Drawing.Size(80, 20);
            this.TXtOrderDt.TabIndex = 294;
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label10.Cursor = System.Windows.Forms.Cursors.Default;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.Black;
            this.label10.Location = new System.Drawing.Point(79, 202);
            this.label10.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label10.Name = "label10";
            this.label10.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label10.Size = new System.Drawing.Size(57, 15);
            this.label10.TabIndex = 291;
            this.label10.Text = "Address :";
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label11.Cursor = System.Windows.Forms.Cursors.Default;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.ForeColor = System.Drawing.Color.Black;
            this.label11.Location = new System.Drawing.Point(403, 76);
            this.label11.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label11.Name = "label11";
            this.label11.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label11.Size = new System.Drawing.Size(76, 15);
            this.label11.TabIndex = 293;
            this.label11.Text = "Order Dates:";
            // 
            // TxtName
            // 
            this.TxtName.Location = new System.Drawing.Point(141, 128);
            this.TxtName.Name = "TxtName";
            this.TxtName.Size = new System.Drawing.Size(211, 20);
            this.TxtName.TabIndex = 277;
            // 
            // TxtPst
            // 
            this.TxtPst.Location = new System.Drawing.Point(140, 230);
            this.TxtPst.Name = "TxtPst";
            this.TxtPst.Size = new System.Drawing.Size(211, 20);
            this.TxtPst.TabIndex = 287;
            // 
            // TxtDesignation
            // 
            this.TxtDesignation.Location = new System.Drawing.Point(141, 154);
            this.TxtDesignation.Name = "TxtDesignation";
            this.TxtDesignation.Size = new System.Drawing.Size(211, 20);
            this.TxtDesignation.TabIndex = 285;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label9.Cursor = System.Windows.Forms.Cursors.Default;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Black;
            this.label9.Location = new System.Drawing.Point(95, 228);
            this.label9.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label9.Name = "label9";
            this.label9.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label9.Size = new System.Drawing.Size(40, 15);
            this.label9.TabIndex = 290;
            this.label9.Text = "Post  :";
            // 
            // TxtAdd
            // 
            this.TxtAdd.Location = new System.Drawing.Point(141, 102);
            this.TxtAdd.Name = "TxtAdd";
            this.TxtAdd.Size = new System.Drawing.Size(211, 20);
            this.TxtAdd.TabIndex = 275;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label6.Cursor = System.Windows.Forms.Cursors.Default;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Black;
            this.label6.Location = new System.Drawing.Point(39, 178);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label6.Size = new System.Drawing.Size(99, 15);
            this.label6.TabIndex = 289;
            this.label6.Text = "CompanyName :";
            // 
            // TxtEmpName
            // 
            this.TxtEmpName.Location = new System.Drawing.Point(142, 76);
            this.TxtEmpName.Name = "TxtEmpName";
            this.TxtEmpName.Size = new System.Drawing.Size(211, 20);
            this.TxtEmpName.TabIndex = 250;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(21, 103);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(119, 15);
            this.label2.TabIndex = 274;
            this.label2.Text = " Candidate Address :";
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(548, 52);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(18, 20);
            this.dateTimePicker2.TabIndex = 273;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            // 
            // TxtDate
            // 
            this.TxtDate.Location = new System.Drawing.Point(486, 52);
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(80, 20);
            this.TxtDate.TabIndex = 271;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label8.Cursor = System.Windows.Forms.Cursors.Default;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Black;
            this.label8.Location = new System.Drawing.Point(5, 154);
            this.label8.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label8.Name = "label8";
            this.label8.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label8.Size = new System.Drawing.Size(137, 15);
            this.label8.TabIndex = 284;
            this.label8.Text = "Employee Designation :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label3.Cursor = System.Windows.Forms.Cursors.Default;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Black;
            this.label3.Location = new System.Drawing.Point(34, 130);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label3.Size = new System.Drawing.Size(105, 15);
            this.label3.TabIndex = 276;
            this.label3.Text = "Employee Name :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(345, 52);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(134, 15);
            this.label1.TabIndex = 272;
            this.label1.Text = " Application Order date:";
            // 
            // LblItemCode
            // 
            this.LblItemCode.AutoSize = true;
            this.LblItemCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblItemCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItemCode.ForeColor = System.Drawing.Color.Black;
            this.LblItemCode.Location = new System.Drawing.Point(36, 80);
            this.LblItemCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblItemCode.Name = "LblItemCode";
            this.LblItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblItemCode.Size = new System.Drawing.Size(103, 15);
            this.LblItemCode.TabIndex = 246;
            this.LblItemCode.Text = "Candidate Name:";
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(548, 27);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 20);
            this.DTP1.TabIndex = 262;
            // 
            // TxtjoinDt
            // 
            this.TxtjoinDt.Location = new System.Drawing.Point(486, 27);
            this.TxtjoinDt.Name = "TxtjoinDt";
            this.TxtjoinDt.Size = new System.Drawing.Size(80, 20);
            this.TxtjoinDt.TabIndex = 258;
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblDate.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Black;
            this.LblDate.Location = new System.Drawing.Point(416, 29);
            this.LblDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblDate.Name = "LblDate";
            this.LblDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblDate.Size = new System.Drawing.Size(63, 15);
            this.LblDate.TabIndex = 261;
            this.LblDate.Text = "Join date :";
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.Location = new System.Drawing.Point(143, 24);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.Size = new System.Drawing.Size(100, 20);
            this.TxtEntryNo.TabIndex = 247;
            // 
            // TxtNo
            // 
            this.TxtNo.Location = new System.Drawing.Point(143, 50);
            this.TxtNo.Name = "TxtNo";
            this.TxtNo.Size = new System.Drawing.Size(160, 20);
            this.TxtNo.TabIndex = 249;
            this.TxtNo.TextChanged += new System.EventHandler(this.TxtNo_TextChanged);
            // 
            // LblBatchNo
            // 
            this.LblBatchNo.AutoSize = true;
            this.LblBatchNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblBatchNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblBatchNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblBatchNo.ForeColor = System.Drawing.Color.Black;
            this.LblBatchNo.Location = new System.Drawing.Point(12, 53);
            this.LblBatchNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblBatchNo.Name = "LblBatchNo";
            this.LblBatchNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblBatchNo.Size = new System.Drawing.Size(129, 15);
            this.LblBatchNo.TabIndex = 245;
            this.LblBatchNo.Text = " Application Order No :";
            // 
            // LblLocationcode
            // 
            this.LblLocationcode.AutoSize = true;
            this.LblLocationcode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblLocationcode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocationcode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocationcode.ForeColor = System.Drawing.Color.Black;
            this.LblLocationcode.Location = new System.Drawing.Point(82, 26);
            this.LblLocationcode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocationcode.Name = "LblLocationcode";
            this.LblLocationcode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocationcode.Size = new System.Drawing.Size(56, 15);
            this.LblLocationcode.TabIndex = 244;
            this.LblLocationcode.Text = "EntryNo :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.FlxGrdoffer);
            this.Edit.Controls.Add(this.TxtEntry1);
            this.Edit.Controls.Add(this.LblEdBatchNo);
            this.Edit.Controls.Add(this.groupBox3);
            this.Edit.Controls.Add(this.label7);
            this.Edit.Controls.Add(this.Btnget);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(669, 308);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // FlxGrdoffer
            // 
            this.FlxGrdoffer.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Rows;
            this.FlxGrdoffer.AutoGenerateColumns = false;
            this.FlxGrdoffer.ColumnInfo = resources.GetString("FlxGrdoffer.ColumnInfo");
            this.FlxGrdoffer.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdoffer.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdoffer.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdoffer.Location = new System.Drawing.Point(12, 80);
            this.FlxGrdoffer.Name = "FlxGrdoffer";
            this.FlxGrdoffer.Rows.Count = 2;
            this.FlxGrdoffer.Rows.DefaultSize = 20;
            this.FlxGrdoffer.Size = new System.Drawing.Size(591, 299);
            this.FlxGrdoffer.StyleInfo = resources.GetString("FlxGrdoffer.StyleInfo");
            this.FlxGrdoffer.TabIndex = 9;
            this.FlxGrdoffer.Tag = "";
            this.FlxGrdoffer.Click += new System.EventHandler(this.FlxGrdoffer_Click);
            // 
            // TxtEntry1
            // 
            this.TxtEntry1.Location = new System.Drawing.Point(147, 16);
            this.TxtEntry1.Name = "TxtEntry1";
            this.TxtEntry1.Size = new System.Drawing.Size(100, 20);
            this.TxtEntry1.TabIndex = 266;
            this.TxtEntry1.DoubleClick += new System.EventHandler(this.TxtEntry1_DoubleClick);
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
            this.LblEdBatchNo.Size = new System.Drawing.Size(59, 15);
            this.LblEdBatchNo.TabIndex = 265;
            this.LblEdBatchNo.Text = "Entry No :";
            // 
            // groupBox3
            // 
            this.groupBox3.Location = new System.Drawing.Point(6, 46);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(634, 177);
            this.groupBox3.TabIndex = 264;
            this.groupBox3.TabStop = false;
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
            // Btnget
            // 
            this.Btnget.BackColor = System.Drawing.Color.White;
            this.Btnget.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnget.BackgroundImage")));
            this.Btnget.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnget.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnget.ForeColor = System.Drawing.Color.White;
            this.Btnget.Location = new System.Drawing.Point(347, 7);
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
            this.BtnShowAll.Location = new System.Drawing.Point(425, 7);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(97, 34);
            this.BtnShowAll.TabIndex = 262;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmJoining
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(691, 348);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmJoining";
            this.Tag = "Joining letter";
            this.Text = "Joining letter";
            this.Activated += new System.EventHandler(this.FrmJoining_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmJoining_FormClosing);
            this.Load += new System.EventHandler(this.FrmJoining_Load);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdoffer)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TXtOrderDt;
        public System.Windows.Forms.Label label11;
        private System.Windows.Forms.TextBox TxtCMpadd;
        public System.Windows.Forms.Label label10;
        public System.Windows.Forms.Label label9;
        public System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtCmpNm;
        private System.Windows.Forms.TextBox TxtPst;
        private System.Windows.Forms.TextBox TxtDesignation;
        public System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox TxtName;
        public System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtAdd;
        public System.Windows.Forms.Label label2;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        public System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtDate;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtjoinDt;
        public System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.TextBox TxtEmpName;
        private System.Windows.Forms.TextBox TxtNo;
        private System.Windows.Forms.TextBox TxtEntryNo;
        public System.Windows.Forms.Label LblItemCode;
        public System.Windows.Forms.Label LblBatchNo;
        public System.Windows.Forms.Label LblLocationcode;
        private System.Windows.Forms.TabPage Edit;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdoffer;
        private System.Windows.Forms.TextBox TxtEntry1;
        public System.Windows.Forms.Label LblEdBatchNo;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Button Btnget;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox TxtAccYear;

    }
}