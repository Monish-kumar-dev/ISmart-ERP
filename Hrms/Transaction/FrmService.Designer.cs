namespace SWOT_MFG
{
    partial class FrmService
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmService));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label12 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.TxtApprv = new System.Windows.Forms.TextBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.TxtDesignation = new System.Windows.Forms.TextBox();
            this.TxtPre = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.label9 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtConduct = new System.Windows.Forms.TextBox();
            this.Txtsign = new System.Windows.Forms.TextBox();
            this.TxtLeave = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.Dtp3 = new System.Windows.Forms.DateTimePicker();
            this.TxtDl = new System.Windows.Forms.TextBox();
            this.Dtp2 = new System.Windows.Forms.DateTimePicker();
            this.TxtDj = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.Txtdept = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtDesig = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtDate = new System.Windows.Forms.TextBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtEntryDt = new System.Windows.Forms.TextBox();
            this.LblDate = new System.Windows.Forms.Label();
            this.TxtEmpName = new System.Windows.Forms.TextBox();
            this.TxtNo = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.LblItemCode = new System.Windows.Forms.Label();
            this.LblBatchNo = new System.Windows.Forms.Label();
            this.LblLocationcode = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.TxtEntry1 = new System.Windows.Forms.TextBox();
            this.LblEdBatchNo = new System.Windows.Forms.Label();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.FlxGrdBatch = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label7 = new System.Windows.Forms.Label();
            this.Btnget = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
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
            this.tabControl1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tabControl1.Location = new System.Drawing.Point(10, 7);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(666, 504);
            this.tabControl1.TabIndex = 2;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.groupBox2);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(658, 476);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.groupBox2.Controls.Add(this.BtnCancel);
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Location = new System.Drawing.Point(5, 408);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(653, 45);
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
            this.BtnCancel.Location = new System.Drawing.Point(322, 15);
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
            this.BtnSubmit.Location = new System.Drawing.Point(216, 15);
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
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.label11);
            this.groupBox1.Controls.Add(this.TxtApprv);
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.TxtDesignation);
            this.groupBox1.Controls.Add(this.TxtPre);
            this.groupBox1.Controls.Add(this.label10);
            this.groupBox1.Controls.Add(this.label9);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.TxtConduct);
            this.groupBox1.Controls.Add(this.Txtsign);
            this.groupBox1.Controls.Add(this.TxtLeave);
            this.groupBox1.Controls.Add(this.label8);
            this.groupBox1.Controls.Add(this.Dtp3);
            this.groupBox1.Controls.Add(this.TxtDl);
            this.groupBox1.Controls.Add(this.Dtp2);
            this.groupBox1.Controls.Add(this.TxtDj);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.Txtdept);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.TxtDesig);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.dateTimePicker2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtDate);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtEntryDt);
            this.groupBox1.Controls.Add(this.LblDate);
            this.groupBox1.Controls.Add(this.TxtEmpName);
            this.groupBox1.Controls.Add(this.TxtNo);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.LblItemCode);
            this.groupBox1.Controls.Add(this.LblBatchNo);
            this.groupBox1.Controls.Add(this.LblLocationcode);
            this.groupBox1.Location = new System.Drawing.Point(5, 4);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(647, 413);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Tag = "Batch No";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label12.Cursor = System.Windows.Forms.Cursors.Default;
            this.label12.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.ForeColor = System.Drawing.Color.Black;
            this.label12.Location = new System.Drawing.Point(67, 339);
            this.label12.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label12.Name = "label12";
            this.label12.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label12.Size = new System.Drawing.Size(84, 15);
            this.label12.TabIndex = 296;
            this.label12.Text = "Approved by  :";
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label11.Cursor = System.Windows.Forms.Cursors.Default;
            this.label11.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.ForeColor = System.Drawing.Color.Black;
            this.label11.Location = new System.Drawing.Point(65, 311);
            this.label11.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label11.Name = "label11";
            this.label11.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label11.Size = new System.Drawing.Size(82, 15);
            this.label11.TabIndex = 295;
            this.label11.Text = "Prepared by  :";
            // 
            // TxtApprv
            // 
            this.TxtApprv.Location = new System.Drawing.Point(153, 335);
            this.TxtApprv.Name = "TxtApprv";
            this.TxtApprv.Size = new System.Drawing.Size(161, 23);
            this.TxtApprv.TabIndex = 294;
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.Location = new System.Drawing.Point(252, 26);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(100, 23);
            this.TxtAccYear.TabIndex = 293;
            // 
            // TxtDesignation
            // 
            this.TxtDesignation.Location = new System.Drawing.Point(154, 281);
            this.TxtDesignation.Name = "TxtDesignation";
            this.TxtDesignation.Size = new System.Drawing.Size(160, 23);
            this.TxtDesignation.TabIndex = 292;
            // 
            // TxtPre
            // 
            this.TxtPre.Location = new System.Drawing.Point(153, 308);
            this.TxtPre.Name = "TxtPre";
            this.TxtPre.Size = new System.Drawing.Size(161, 23);
            this.TxtPre.TabIndex = 286;
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label10.Cursor = System.Windows.Forms.Cursors.Default;
            this.label10.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.Black;
            this.label10.Location = new System.Drawing.Point(68, 283);
            this.label10.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label10.Name = "label10";
            this.label10.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label10.Size = new System.Drawing.Size(81, 15);
            this.label10.TabIndex = 291;
            this.label10.Text = "Designation  :";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label9.Cursor = System.Windows.Forms.Cursors.Default;
            this.label9.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Black;
            this.label9.Location = new System.Drawing.Point(23, 258);
            this.label9.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label9.Name = "label9";
            this.label9.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label9.Size = new System.Drawing.Size(128, 15);
            this.label9.TabIndex = 290;
            this.label9.Text = "Authorised Signatory :";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label6.Cursor = System.Windows.Forms.Cursors.Default;
            this.label6.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Black;
            this.label6.Location = new System.Drawing.Point(90, 232);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label6.Size = new System.Drawing.Size(58, 15);
            this.label6.TabIndex = 289;
            this.label6.Text = "Conduct :";
            // 
            // TxtConduct
            // 
            this.TxtConduct.Location = new System.Drawing.Point(154, 231);
            this.TxtConduct.Name = "TxtConduct";
            this.TxtConduct.Size = new System.Drawing.Size(159, 23);
            this.TxtConduct.TabIndex = 288;
            // 
            // Txtsign
            // 
            this.Txtsign.Location = new System.Drawing.Point(154, 256);
            this.Txtsign.Name = "Txtsign";
            this.Txtsign.Size = new System.Drawing.Size(159, 23);
            this.Txtsign.TabIndex = 287;
            this.Txtsign.TextChanged += new System.EventHandler(this.textBox7_TextChanged);
            // 
            // TxtLeave
            // 
            this.TxtLeave.Location = new System.Drawing.Point(154, 206);
            this.TxtLeave.Name = "TxtLeave";
            this.TxtLeave.Size = new System.Drawing.Size(160, 23);
            this.TxtLeave.TabIndex = 285;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label8.Cursor = System.Windows.Forms.Cursors.Default;
            this.label8.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Black;
            this.label8.Location = new System.Drawing.Point(40, 208);
            this.label8.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label8.Name = "label8";
            this.label8.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label8.Size = new System.Drawing.Size(111, 15);
            this.label8.TabIndex = 284;
            this.label8.Text = "Reason of Leaving :";
            // 
            // Dtp3
            // 
            this.Dtp3.Location = new System.Drawing.Point(229, 180);
            this.Dtp3.Name = "Dtp3";
            this.Dtp3.Size = new System.Drawing.Size(18, 23);
            this.Dtp3.TabIndex = 283;
            this.Dtp3.ValueChanged += new System.EventHandler(this.Dtp3_ValueChanged);
            // 
            // TxtDl
            // 
            this.TxtDl.Location = new System.Drawing.Point(154, 179);
            this.TxtDl.Name = "TxtDl";
            this.TxtDl.Size = new System.Drawing.Size(89, 23);
            this.TxtDl.TabIndex = 282;
            // 
            // Dtp2
            // 
            this.Dtp2.Location = new System.Drawing.Point(229, 155);
            this.Dtp2.Name = "Dtp2";
            this.Dtp2.Size = new System.Drawing.Size(18, 23);
            this.Dtp2.TabIndex = 281;
            this.Dtp2.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // TxtDj
            // 
            this.TxtDj.Location = new System.Drawing.Point(154, 155);
            this.TxtDj.Name = "TxtDj";
            this.TxtDj.Size = new System.Drawing.Size(89, 23);
            this.TxtDj.TabIndex = 280;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label5.Cursor = System.Windows.Forms.Cursors.Default;
            this.label5.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Black;
            this.label5.Location = new System.Drawing.Point(52, 183);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label5.Size = new System.Drawing.Size(98, 15);
            this.label5.TabIndex = 279;
            this.label5.Text = "Date Of Leaving :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label4.Cursor = System.Windows.Forms.Cursors.Default;
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Black;
            this.label4.Location = new System.Drawing.Point(55, 158);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label4.Size = new System.Drawing.Size(96, 15);
            this.label4.TabIndex = 278;
            this.label4.Text = "Date Of Joining :";
            // 
            // Txtdept
            // 
            this.Txtdept.Location = new System.Drawing.Point(154, 129);
            this.Txtdept.Name = "Txtdept";
            this.Txtdept.Size = new System.Drawing.Size(159, 23);
            this.Txtdept.TabIndex = 277;
            this.Txtdept.TextChanged += new System.EventHandler(this.Txtdept_TextChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label3.Cursor = System.Windows.Forms.Cursors.Default;
            this.label3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Black;
            this.label3.Location = new System.Drawing.Point(75, 133);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label3.Size = new System.Drawing.Size(77, 15);
            this.label3.TabIndex = 276;
            this.label3.Text = "Department :";
            // 
            // TxtDesig
            // 
            this.TxtDesig.Location = new System.Drawing.Point(154, 104);
            this.TxtDesig.Name = "TxtDesig";
            this.TxtDesig.Size = new System.Drawing.Size(159, 23);
            this.TxtDesig.TabIndex = 275;
            this.TxtDesig.TextChanged += new System.EventHandler(this.TxtDesig_TextChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(74, 108);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(78, 15);
            this.label2.TabIndex = 274;
            this.label2.Text = "Designation :";
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(553, 52);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(18, 23);
            this.dateTimePicker2.TabIndex = 273;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(359, 56);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(112, 15);
            this.label1.TabIndex = 272;
            this.label1.Text = "Exit Interview Date:";
            // 
            // TxtDate
            // 
            this.TxtDate.Location = new System.Drawing.Point(472, 52);
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(97, 23);
            this.TxtDate.TabIndex = 271;
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(552, 25);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 23);
            this.DTP1.TabIndex = 262;
            // 
            // TxtEntryDt
            // 
            this.TxtEntryDt.Location = new System.Drawing.Point(471, 25);
            this.TxtEntryDt.Name = "TxtEntryDt";
            this.TxtEntryDt.Size = new System.Drawing.Size(89, 23);
            this.TxtEntryDt.TabIndex = 258;
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblDate.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Black;
            this.LblDate.Location = new System.Drawing.Point(403, 29);
            this.LblDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblDate.Name = "LblDate";
            this.LblDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblDate.Size = new System.Drawing.Size(68, 15);
            this.LblDate.TabIndex = 261;
            this.LblDate.Text = "Enrty date :";
            // 
            // TxtEmpName
            // 
            this.TxtEmpName.Location = new System.Drawing.Point(154, 78);
            this.TxtEmpName.Name = "TxtEmpName";
            this.TxtEmpName.Size = new System.Drawing.Size(160, 23);
            this.TxtEmpName.TabIndex = 250;
            // 
            // TxtNo
            // 
            this.TxtNo.Location = new System.Drawing.Point(154, 52);
            this.TxtNo.Name = "TxtNo";
            this.TxtNo.Size = new System.Drawing.Size(98, 23);
            this.TxtNo.TabIndex = 249;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.Location = new System.Drawing.Point(154, 26);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.Size = new System.Drawing.Size(100, 23);
            this.TxtEntryNo.TabIndex = 247;
            // 
            // LblItemCode
            // 
            this.LblItemCode.AutoSize = true;
            this.LblItemCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblItemCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblItemCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItemCode.ForeColor = System.Drawing.Color.Black;
            this.LblItemCode.Location = new System.Drawing.Point(15, 81);
            this.LblItemCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblItemCode.Name = "LblItemCode";
            this.LblItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblItemCode.Size = new System.Drawing.Size(137, 15);
            this.LblItemCode.TabIndex = 246;
            this.LblItemCode.Text = "Name Of The Employee :";
            // 
            // LblBatchNo
            // 
            this.LblBatchNo.AutoSize = true;
            this.LblBatchNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblBatchNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblBatchNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblBatchNo.ForeColor = System.Drawing.Color.Black;
            this.LblBatchNo.Location = new System.Drawing.Point(47, 54);
            this.LblBatchNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblBatchNo.Name = "LblBatchNo";
            this.LblBatchNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblBatchNo.Size = new System.Drawing.Size(105, 15);
            this.LblBatchNo.TabIndex = 245;
            this.LblBatchNo.Text = "Exit Interview No :";
            // 
            // LblLocationcode
            // 
            this.LblLocationcode.AutoSize = true;
            this.LblLocationcode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblLocationcode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocationcode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocationcode.ForeColor = System.Drawing.Color.Black;
            this.LblLocationcode.Location = new System.Drawing.Point(95, 29);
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
            this.Edit.Controls.Add(this.TxtEntry1);
            this.Edit.Controls.Add(this.LblEdBatchNo);
            this.Edit.Controls.Add(this.groupBox3);
            this.Edit.Controls.Add(this.label7);
            this.Edit.Controls.Add(this.Btnget);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(658, 476);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // TxtEntry1
            // 
            this.TxtEntry1.Location = new System.Drawing.Point(147, 15);
            this.TxtEntry1.Name = "TxtEntry1";
            this.TxtEntry1.Size = new System.Drawing.Size(100, 23);
            this.TxtEntry1.TabIndex = 266;
            this.TxtEntry1.DoubleClick += new System.EventHandler(this.TxtEntry1_DoubleClick);
            // 
            // LblEdBatchNo
            // 
            this.LblEdBatchNo.AutoSize = true;
            this.LblEdBatchNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblEdBatchNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblEdBatchNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEdBatchNo.ForeColor = System.Drawing.Color.Black;
            this.LblEdBatchNo.Location = new System.Drawing.Point(86, 19);
            this.LblEdBatchNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEdBatchNo.Name = "LblEdBatchNo";
            this.LblEdBatchNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblEdBatchNo.Size = new System.Drawing.Size(59, 15);
            this.LblEdBatchNo.TabIndex = 265;
            this.LblEdBatchNo.Text = "Entry No :";
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.FlxGrdBatch);
            this.groupBox3.Location = new System.Drawing.Point(6, 46);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(634, 377);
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
            this.FlxGrdBatch.Location = new System.Drawing.Point(41, 35);
            this.FlxGrdBatch.Name = "FlxGrdBatch";
            this.FlxGrdBatch.Rows.Count = 2;
            this.FlxGrdBatch.Rows.DefaultSize = 20;
            this.FlxGrdBatch.Size = new System.Drawing.Size(491, 275);
            this.FlxGrdBatch.StyleInfo = resources.GetString("FlxGrdBatch.StyleInfo");
            this.FlxGrdBatch.TabIndex = 9;
            this.FlxGrdBatch.Tag = "";
            this.FlxGrdBatch.TextChanged += new System.EventHandler(this.FlxGrdBatchNoo_TextChanged);
            this.FlxGrdBatch.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxGrdBatchNoo_MouseClick);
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
            this.Btnget.Location = new System.Drawing.Point(315, 6);
            this.Btnget.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.Btnget.Name = "Btnget";
            this.Btnget.Size = new System.Drawing.Size(80, 34);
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
            this.BtnShowAll.Location = new System.Drawing.Point(405, 6);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(81, 34);
            this.BtnShowAll.TabIndex = 262;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmService
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(674, 496);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmService";
            this.Tag = "Service Certificate";
            this.Text = "Service Certificate";
            this.Activated += new System.EventHandler(this.FrmService_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmService_FormClosing);
            this.Load += new System.EventHandler(this.FrmService_Load);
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
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        public System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtDate;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtEntryDt;
        public System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.TextBox TxtEmpName;
        private System.Windows.Forms.TextBox TxtNo;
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
        private System.Windows.Forms.TextBox TxtDesig;
        public System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox Txtdept;
        public System.Windows.Forms.Label label3;
        private System.Windows.Forms.DateTimePicker Dtp3;
        private System.Windows.Forms.TextBox TxtDl;
        private System.Windows.Forms.DateTimePicker Dtp2;
        private System.Windows.Forms.TextBox TxtDj;
        public System.Windows.Forms.Label label5;
        public System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtDesignation;
        public System.Windows.Forms.Label label10;
        public System.Windows.Forms.Label label9;
        public System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtConduct;
        private System.Windows.Forms.TextBox Txtsign;
        private System.Windows.Forms.TextBox TxtLeave;
        public System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox TxtPre;
        private System.Windows.Forms.TextBox TxtAccYear;
        public System.Windows.Forms.Label label12;
        public System.Windows.Forms.Label label11;
        private System.Windows.Forms.TextBox TxtApprv;
    }
}