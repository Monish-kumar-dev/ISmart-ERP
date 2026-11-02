namespace SWOT_MFG
{
    partial class FrmCallLetter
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCallLetter));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.Txtregards = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtCntct = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.label9 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtCmpny = new System.Windows.Forms.TextBox();
            this.TxtCmpAdd = new System.Windows.Forms.TextBox();
            this.TxtTme = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.Dtp2 = new System.Windows.Forms.DateTimePicker();
            this.TxtInDt = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtDesig = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtDate = new System.Windows.Forms.TextBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtEntryDt = new System.Windows.Forms.TextBox();
            this.LblDate = new System.Windows.Forms.Label();
            this.TxtAdd = new System.Windows.Forms.TextBox();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.LblItemCode = new System.Windows.Forms.Label();
            this.LblBatchNo = new System.Windows.Forms.Label();
            this.LblLocationcode = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.TxtCl = new System.Windows.Forms.TextBox();
            this.LblEdBatchNo = new System.Windows.Forms.Label();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.FlxGrdBatchNoo = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label7 = new System.Windows.Forms.Label();
            this.Btnget = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.Edit.SuspendLayout();
            this.groupBox3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatchNoo)).BeginInit();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.Edit);
            this.tabControl1.Location = new System.Drawing.Point(3, 3);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(681, 350);
            this.tabControl1.TabIndex = 3;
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
            this.Add.Size = new System.Drawing.Size(673, 324);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.groupBox2.Controls.Add(this.BtnCancel);
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Location = new System.Drawing.Point(3, 264);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(673, 48);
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
            this.BtnCancel.Location = new System.Drawing.Point(324, 10);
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
            this.BtnSubmit.Location = new System.Drawing.Point(218, 10);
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
            this.groupBox1.Controls.Add(this.Txtregards);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.TxtCntct);
            this.groupBox1.Controls.Add(this.label10);
            this.groupBox1.Controls.Add(this.label9);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.TxtCmpny);
            this.groupBox1.Controls.Add(this.TxtCmpAdd);
            this.groupBox1.Controls.Add(this.TxtTme);
            this.groupBox1.Controls.Add(this.label8);
            this.groupBox1.Controls.Add(this.Dtp2);
            this.groupBox1.Controls.Add(this.TxtInDt);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.TxtDesig);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.dateTimePicker2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtDate);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtEntryDt);
            this.groupBox1.Controls.Add(this.LblDate);
            this.groupBox1.Controls.Add(this.TxtAdd);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.LblItemCode);
            this.groupBox1.Controls.Add(this.LblBatchNo);
            this.groupBox1.Controls.Add(this.LblLocationcode);
            this.groupBox1.Location = new System.Drawing.Point(6, 6);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(670, 312);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Tag = "Batch No";
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.Location = new System.Drawing.Point(215, 16);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(100, 20);
            this.TxtAccYear.TabIndex = 295;
            // 
            // Txtregards
            // 
            this.Txtregards.Location = new System.Drawing.Point(115, 211);
            this.Txtregards.Name = "Txtregards";
            this.Txtregards.Size = new System.Drawing.Size(200, 20);
            this.Txtregards.TabIndex = 294;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label3.Cursor = System.Windows.Forms.Cursors.Default;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Black;
            this.label3.Location = new System.Drawing.Point(50, 211);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label3.Size = new System.Drawing.Size(63, 15);
            this.label3.TabIndex = 293;
            this.label3.Text = "Regards  :";
            // 
            // TxtCntct
            // 
            this.TxtCntct.Location = new System.Drawing.Point(115, 185);
            this.TxtCntct.Name = "TxtCntct";
            this.TxtCntct.Size = new System.Drawing.Size(200, 20);
            this.TxtCntct.TabIndex = 292;
            this.TxtCntct.TextChanged += new System.EventHandler(this.TxtCntct_TextChanged);
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label10.Cursor = System.Windows.Forms.Cursors.Default;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.Black;
            this.label10.Location = new System.Drawing.Point(41, 186);
            this.label10.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label10.Name = "label10";
            this.label10.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label10.Size = new System.Drawing.Size(73, 15);
            this.label10.TabIndex = 291;
            this.label10.Text = "Contact No :";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label9.Cursor = System.Windows.Forms.Cursors.Default;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Black;
            this.label9.Location = new System.Drawing.Point(3, 163);
            this.label9.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label9.Name = "label9";
            this.label9.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label9.Size = new System.Drawing.Size(112, 15);
            this.label9.TabIndex = 290;
            this.label9.Text = "Company Address :";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label6.Cursor = System.Windows.Forms.Cursors.Default;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Black;
            this.label6.Location = new System.Drawing.Point(12, 140);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label6.Size = new System.Drawing.Size(102, 15);
            this.label6.TabIndex = 289;
            this.label6.Text = "Company Name :";
            this.label6.Click += new System.EventHandler(this.label6_Click);
            // 
            // TxtCmpny
            // 
            this.TxtCmpny.Location = new System.Drawing.Point(116, 136);
            this.TxtCmpny.Name = "TxtCmpny";
            this.TxtCmpny.Size = new System.Drawing.Size(199, 20);
            this.TxtCmpny.TabIndex = 288;
            // 
            // TxtCmpAdd
            // 
            this.TxtCmpAdd.Location = new System.Drawing.Point(116, 161);
            this.TxtCmpAdd.Name = "TxtCmpAdd";
            this.TxtCmpAdd.Size = new System.Drawing.Size(199, 20);
            this.TxtCmpAdd.TabIndex = 287;
            // 
            // TxtTme
            // 
            this.TxtTme.Location = new System.Drawing.Point(451, 63);
            this.TxtTme.Name = "TxtTme";
            this.TxtTme.Size = new System.Drawing.Size(97, 20);
            this.TxtTme.TabIndex = 285;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label8.Cursor = System.Windows.Forms.Cursors.Default;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Black;
            this.label8.Location = new System.Drawing.Point(354, 65);
            this.label8.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label8.Name = "label8";
            this.label8.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label8.Size = new System.Drawing.Size(95, 15);
            this.label8.TabIndex = 284;
            this.label8.Text = "Interview Time  :";
            // 
            // Dtp2
            // 
            this.Dtp2.Location = new System.Drawing.Point(188, 111);
            this.Dtp2.Name = "Dtp2";
            this.Dtp2.Size = new System.Drawing.Size(18, 20);
            this.Dtp2.TabIndex = 281;
            this.Dtp2.ValueChanged += new System.EventHandler(this.Dtp2_ValueChanged);
            // 
            // TxtInDt
            // 
            this.TxtInDt.Location = new System.Drawing.Point(116, 111);
            this.TxtInDt.Name = "TxtInDt";
            this.TxtInDt.Size = new System.Drawing.Size(89, 20);
            this.TxtInDt.TabIndex = 280;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label4.Cursor = System.Windows.Forms.Cursors.Default;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Black;
            this.label4.Location = new System.Drawing.Point(27, 113);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label4.Size = new System.Drawing.Size(87, 15);
            this.label4.TabIndex = 278;
            this.label4.Text = "InterviewDate :";
            // 
            // TxtDesig
            // 
            this.TxtDesig.Location = new System.Drawing.Point(116, 87);
            this.TxtDesig.Name = "TxtDesig";
            this.TxtDesig.Size = new System.Drawing.Size(199, 20);
            this.TxtDesig.TabIndex = 275;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(28, 89);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(87, 15);
            this.label2.TabIndex = 274;
            this.label2.Text = " For Posistion :";
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(530, 39);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(18, 20);
            this.dateTimePicker2.TabIndex = 273;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(339, 41);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(110, 15);
            this.label1.TabIndex = 272;
            this.label1.Text = "Exit Interview Date:";
            // 
            // TxtDate
            // 
            this.TxtDate.Location = new System.Drawing.Point(451, 39);
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(97, 20);
            this.TxtDate.TabIndex = 271;
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(530, 15);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 20);
            this.DTP1.TabIndex = 262;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // TxtEntryDt
            // 
            this.TxtEntryDt.Location = new System.Drawing.Point(451, 15);
            this.TxtEntryDt.Name = "TxtEntryDt";
            this.TxtEntryDt.Size = new System.Drawing.Size(97, 20);
            this.TxtEntryDt.TabIndex = 258;
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblDate.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Black;
            this.LblDate.Location = new System.Drawing.Point(410, 17);
            this.LblDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblDate.Name = "LblDate";
            this.LblDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblDate.Size = new System.Drawing.Size(39, 15);
            this.LblDate.TabIndex = 261;
            this.LblDate.Text = "Date :";
            // 
            // TxtAdd
            // 
            this.TxtAdd.Location = new System.Drawing.Point(116, 63);
            this.TxtAdd.Name = "TxtAdd";
            this.TxtAdd.Size = new System.Drawing.Size(199, 20);
            this.TxtAdd.TabIndex = 250;
            // 
            // TxtTo
            // 
            this.TxtTo.Location = new System.Drawing.Point(117, 40);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(198, 20);
            this.TxtTo.TabIndex = 249;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.Location = new System.Drawing.Point(117, 16);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.Size = new System.Drawing.Size(100, 20);
            this.TxtEntryNo.TabIndex = 247;
            // 
            // LblItemCode
            // 
            this.LblItemCode.AutoSize = true;
            this.LblItemCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblItemCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItemCode.ForeColor = System.Drawing.Color.Black;
            this.LblItemCode.Location = new System.Drawing.Point(57, 65);
            this.LblItemCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblItemCode.Name = "LblItemCode";
            this.LblItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblItemCode.Size = new System.Drawing.Size(57, 15);
            this.LblItemCode.TabIndex = 246;
            this.LblItemCode.Text = "Address :";
            // 
            // LblBatchNo
            // 
            this.LblBatchNo.AutoSize = true;
            this.LblBatchNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblBatchNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblBatchNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblBatchNo.ForeColor = System.Drawing.Color.Black;
            this.LblBatchNo.Location = new System.Drawing.Point(86, 43);
            this.LblBatchNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblBatchNo.Name = "LblBatchNo";
            this.LblBatchNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblBatchNo.Size = new System.Drawing.Size(27, 15);
            this.LblBatchNo.TabIndex = 245;
            this.LblBatchNo.Text = "To :";
            this.LblBatchNo.Click += new System.EventHandler(this.LblBatchNo_Click);
            // 
            // LblLocationcode
            // 
            this.LblLocationcode.AutoSize = true;
            this.LblLocationcode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblLocationcode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocationcode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocationcode.ForeColor = System.Drawing.Color.Black;
            this.LblLocationcode.Location = new System.Drawing.Point(25, 17);
            this.LblLocationcode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocationcode.Name = "LblLocationcode";
            this.LblLocationcode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocationcode.Size = new System.Drawing.Size(89, 15);
            this.LblLocationcode.TabIndex = 244;
            this.LblLocationcode.Text = "Call Letter NO :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.TxtCl);
            this.Edit.Controls.Add(this.LblEdBatchNo);
            this.Edit.Controls.Add(this.groupBox3);
            this.Edit.Controls.Add(this.label7);
            this.Edit.Controls.Add(this.Btnget);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(673, 324);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // TxtCl
            // 
            this.TxtCl.Location = new System.Drawing.Point(147, 15);
            this.TxtCl.Name = "TxtCl";
            this.TxtCl.Size = new System.Drawing.Size(100, 20);
            this.TxtCl.TabIndex = 266;
            this.TxtCl.TextChanged += new System.EventHandler(this.TxtCl_TextChanged);
            this.TxtCl.DoubleClick += new System.EventHandler(this.TxtCl_DoubleClick);
            // 
            // LblEdBatchNo
            // 
            this.LblEdBatchNo.AutoSize = true;
            this.LblEdBatchNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblEdBatchNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblEdBatchNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEdBatchNo.ForeColor = System.Drawing.Color.Black;
            this.LblEdBatchNo.Location = new System.Drawing.Point(61, 18);
            this.LblEdBatchNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEdBatchNo.Name = "LblEdBatchNo";
            this.LblEdBatchNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblEdBatchNo.Size = new System.Drawing.Size(84, 15);
            this.LblEdBatchNo.TabIndex = 265;
            this.LblEdBatchNo.Text = "Call Letter No:";
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.FlxGrdBatchNoo);
            this.groupBox3.Location = new System.Drawing.Point(6, 46);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(662, 282);
            this.groupBox3.TabIndex = 264;
            this.groupBox3.TabStop = false;
            // 
            // FlxGrdBatchNoo
            // 
            this.FlxGrdBatchNoo.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Rows;
            this.FlxGrdBatchNoo.AutoGenerateColumns = false;
            this.FlxGrdBatchNoo.ColumnInfo = resources.GetString("FlxGrdBatchNoo.ColumnInfo");
            this.FlxGrdBatchNoo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdBatchNoo.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdBatchNoo.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdBatchNoo.Location = new System.Drawing.Point(21, 19);
            this.FlxGrdBatchNoo.Name = "FlxGrdBatchNoo";
            this.FlxGrdBatchNoo.Rows.Count = 2;
            this.FlxGrdBatchNoo.Rows.DefaultSize = 20;
            this.FlxGrdBatchNoo.Size = new System.Drawing.Size(591, 223);
            this.FlxGrdBatchNoo.StyleInfo = resources.GetString("FlxGrdBatchNoo.StyleInfo");
            this.FlxGrdBatchNoo.TabIndex = 9;
            this.FlxGrdBatchNoo.Tag = "";
            this.FlxGrdBatchNoo.Click += new System.EventHandler(this.FlxGrdBatchNoo_Click);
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
            // FrmCallLetter
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(687, 347);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCallLetter";
            this.Tag = "CallLetter";
            this.Text = "CallLetter";
            this.Activated += new System.EventHandler(this.FrmCallLetter_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCallLetter_FormClosing);
            this.Load += new System.EventHandler(this.FrmCallLetter_Load);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            this.groupBox3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatchNoo)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtCntct;
        public System.Windows.Forms.Label label10;
        public System.Windows.Forms.Label label9;
        public System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtCmpny;
        private System.Windows.Forms.TextBox TxtCmpAdd;
        private System.Windows.Forms.TextBox TxtTme;
        public System.Windows.Forms.Label label8;
        private System.Windows.Forms.DateTimePicker Dtp2;
        private System.Windows.Forms.TextBox TxtInDt;
        public System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtDesig;
        public System.Windows.Forms.Label label2;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        public System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtDate;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtEntryDt;
        public System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.TextBox TxtAdd;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtEntryNo;
        public System.Windows.Forms.Label LblItemCode;
        public System.Windows.Forms.Label LblBatchNo;
        public System.Windows.Forms.Label LblLocationcode;
        private System.Windows.Forms.TabPage Edit;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdBatchNoo;
        private System.Windows.Forms.TextBox TxtCl;
        public System.Windows.Forms.Label LblEdBatchNo;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Button Btnget;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TextBox Txtregards;
        public System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtAccYear;
    }
}