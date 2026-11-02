namespace SWOT_MFG
{
    partial class FrmInduction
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmInduction));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.TxtApproveBy = new System.Windows.Forms.TextBox();
            this.label11 = new System.Windows.Forms.Label();
            this.TxtPrep = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.Btnsubmit = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GridInduction = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtDepartment = new System.Windows.Forms.TextBox();
            this.Textdesignation = new System.Windows.Forms.TextBox();
            this.TxtJoinDt = new System.Windows.Forms.TextBox();
            this.TxtEntryDt = new System.Windows.Forms.TextBox();
            this.Txtcandidate = new System.Windows.Forms.TextBox();
            this.TxtJoinNo = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.groupBox5 = new System.Windows.Forms.GroupBox();
            this.FlxGrdBatchNo = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.buttonShow = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.textBox8 = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridInduction)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.Edit.SuspendLayout();
            this.groupBox5.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatchNo)).BeginInit();
            this.groupBox4.SuspendLayout();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.Edit);
            this.tabControl1.Location = new System.Drawing.Point(1, 1);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(772, 463);
            this.tabControl1.TabIndex = 0;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.Controls.Add(this.TxtApproveBy);
            this.Add.Controls.Add(this.label11);
            this.Add.Controls.Add(this.TxtPrep);
            this.Add.Controls.Add(this.label10);
            this.Add.Controls.Add(this.groupBox3);
            this.Add.Controls.Add(this.groupBox2);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(764, 437);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.UseVisualStyleBackColor = true;
            // 
            // TxtApproveBy
            // 
            this.TxtApproveBy.Location = new System.Drawing.Point(454, 358);
            this.TxtApproveBy.Name = "TxtApproveBy";
            this.TxtApproveBy.Size = new System.Drawing.Size(151, 20);
            this.TxtApproveBy.TabIndex = 14;
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.Location = new System.Drawing.Point(373, 360);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(74, 15);
            this.label11.TabIndex = 13;
            this.label11.Text = "ApprovedBy:";
            // 
            // TxtPrep
            // 
            this.TxtPrep.Location = new System.Drawing.Point(118, 358);
            this.TxtPrep.Name = "TxtPrep";
            this.TxtPrep.Size = new System.Drawing.Size(151, 20);
            this.TxtPrep.TabIndex = 12;
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(34, 360);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(74, 15);
            this.label10.TabIndex = 11;
            this.label10.Text = "PreparedBy:";
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.BtnCancel);
            this.groupBox3.Controls.Add(this.Btnsubmit);
            this.groupBox3.Location = new System.Drawing.Point(3, 390);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(747, 38);
            this.groupBox3.TabIndex = 2;
            this.groupBox3.TabStop = false;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(344, 5);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 7;
            this.BtnCancel.Text = "Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // Btnsubmit
            // 
            this.Btnsubmit.BackColor = System.Drawing.Color.White;
            this.Btnsubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnsubmit.BackgroundImage")));
            this.Btnsubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnsubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnsubmit.ForeColor = System.Drawing.Color.White;
            this.Btnsubmit.Location = new System.Drawing.Point(238, 4);
            this.Btnsubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Btnsubmit.Name = "Btnsubmit";
            this.Btnsubmit.Size = new System.Drawing.Size(100, 34);
            this.Btnsubmit.TabIndex = 6;
            this.Btnsubmit.Text = "&Submit";
            this.Btnsubmit.UseVisualStyleBackColor = false;
            this.Btnsubmit.Click += new System.EventHandler(this.Btnsubmit_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GridInduction);
            this.groupBox2.Location = new System.Drawing.Point(9, 148);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(747, 184);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GridInduction
            // 
            this.GridInduction.BackColor = System.Drawing.Color.White;
            this.GridInduction.ColumnInfo = resources.GetString("GridInduction.ColumnInfo");
            this.GridInduction.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridInduction.Location = new System.Drawing.Point(6, 11);
            this.GridInduction.Name = "GridInduction";
            this.GridInduction.Rows.Count = 2;
            this.GridInduction.Rows.DefaultSize = 20;
            this.GridInduction.Size = new System.Drawing.Size(735, 172);
            this.GridInduction.StyleInfo = resources.GetString("GridInduction.StyleInfo");
            this.GridInduction.TabIndex = 53;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Controls.Add(this.label9);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.label7);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtDepartment);
            this.groupBox1.Controls.Add(this.Textdesignation);
            this.groupBox1.Controls.Add(this.TxtJoinDt);
            this.groupBox1.Controls.Add(this.TxtEntryDt);
            this.groupBox1.Controls.Add(this.Txtcandidate);
            this.groupBox1.Controls.Add(this.TxtJoinNo);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(758, 139);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.Location = new System.Drawing.Point(215, 19);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(100, 20);
            this.TxtLocationName.TabIndex = 19;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.Location = new System.Drawing.Point(115, 19);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(100, 20);
            this.TxtLocationCode.TabIndex = 18;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(28, 21);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(86, 15);
            this.label9.TabIndex = 17;
            this.label9.Text = "LocationCode:";
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(535, 47);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 20);
            this.DTP2.TabIndex = 16;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(534, 21);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 20);
            this.DTP1.TabIndex = 15;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.Location = new System.Drawing.Point(214, 43);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(100, 20);
            this.TxtAccYear.TabIndex = 14;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(370, 72);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(78, 15);
            this.label7.TabIndex = 13;
            this.label7.Text = "Department :";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(370, 48);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(79, 15);
            this.label6.TabIndex = 12;
            this.label6.Text = "Joining Date:";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(382, 23);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(69, 15);
            this.label5.TabIndex = 11;
            this.label5.Text = "Entry Date :";
            this.label5.Click += new System.EventHandler(this.label5_Click);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(33, 112);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(79, 15);
            this.label4.TabIndex = 10;
            this.label4.Text = "Designation :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(7, 91);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(106, 15);
            this.label3.TabIndex = 9;
            this.label3.Text = "Candidate Name :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(61, 68);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(52, 15);
            this.label2.TabIndex = 8;
            this.label2.Text = "Join No:";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(60, 47);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(55, 15);
            this.label1.TabIndex = 7;
            this.label1.Text = "EntryNO:";
            // 
            // TxtDepartment
            // 
            this.TxtDepartment.Location = new System.Drawing.Point(451, 71);
            this.TxtDepartment.Name = "TxtDepartment";
            this.TxtDepartment.Size = new System.Drawing.Size(100, 20);
            this.TxtDepartment.TabIndex = 6;
            // 
            // Textdesignation
            // 
            this.Textdesignation.Location = new System.Drawing.Point(115, 113);
            this.Textdesignation.Name = "Textdesignation";
            this.Textdesignation.Size = new System.Drawing.Size(100, 20);
            this.Textdesignation.TabIndex = 5;
            // 
            // TxtJoinDt
            // 
            this.TxtJoinDt.Location = new System.Drawing.Point(451, 47);
            this.TxtJoinDt.Name = "TxtJoinDt";
            this.TxtJoinDt.Size = new System.Drawing.Size(100, 20);
            this.TxtJoinDt.TabIndex = 4;
            // 
            // TxtEntryDt
            // 
            this.TxtEntryDt.Location = new System.Drawing.Point(451, 21);
            this.TxtEntryDt.Name = "TxtEntryDt";
            this.TxtEntryDt.Size = new System.Drawing.Size(100, 20);
            this.TxtEntryDt.TabIndex = 3;
            // 
            // Txtcandidate
            // 
            this.Txtcandidate.Location = new System.Drawing.Point(115, 90);
            this.Txtcandidate.Name = "Txtcandidate";
            this.Txtcandidate.Size = new System.Drawing.Size(100, 20);
            this.Txtcandidate.TabIndex = 2;
            // 
            // TxtJoinNo
            // 
            this.TxtJoinNo.Location = new System.Drawing.Point(115, 66);
            this.TxtJoinNo.Name = "TxtJoinNo";
            this.TxtJoinNo.Size = new System.Drawing.Size(100, 20);
            this.TxtJoinNo.TabIndex = 1;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.Location = new System.Drawing.Point(115, 43);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.Size = new System.Drawing.Size(100, 20);
            this.TxtEntryNo.TabIndex = 0;
            // 
            // Edit
            // 
            this.Edit.Controls.Add(this.groupBox5);
            this.Edit.Controls.Add(this.groupBox4);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(764, 437);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            this.Edit.UseVisualStyleBackColor = true;
            // 
            // groupBox5
            // 
            this.groupBox5.Controls.Add(this.FlxGrdBatchNo);
            this.groupBox5.Location = new System.Drawing.Point(5, 66);
            this.groupBox5.Name = "groupBox5";
            this.groupBox5.Size = new System.Drawing.Size(755, 365);
            this.groupBox5.TabIndex = 1;
            this.groupBox5.TabStop = false;
            // 
            // FlxGrdBatchNo
            // 
            this.FlxGrdBatchNo.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Rows;
            this.FlxGrdBatchNo.AutoGenerateColumns = false;
            this.FlxGrdBatchNo.ColumnInfo = resources.GetString("FlxGrdBatchNo.ColumnInfo");
            this.FlxGrdBatchNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdBatchNo.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdBatchNo.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdBatchNo.Location = new System.Drawing.Point(6, 26);
            this.FlxGrdBatchNo.Name = "FlxGrdBatchNo";
            this.FlxGrdBatchNo.Rows.Count = 2;
            this.FlxGrdBatchNo.Rows.DefaultSize = 20;
            this.FlxGrdBatchNo.Size = new System.Drawing.Size(747, 333);
            this.FlxGrdBatchNo.StyleInfo = resources.GetString("FlxGrdBatchNo.StyleInfo");
            this.FlxGrdBatchNo.TabIndex = 11;
            this.FlxGrdBatchNo.Tag = "";
            this.FlxGrdBatchNo.Click += new System.EventHandler(this.FlxGrdBatchNo_Click);
            // 
            // groupBox4
            // 
            this.groupBox4.Controls.Add(this.buttonShow);
            this.groupBox4.Controls.Add(this.BtnProcess);
            this.groupBox4.Controls.Add(this.textBox8);
            this.groupBox4.Controls.Add(this.label8);
            this.groupBox4.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox4.Location = new System.Drawing.Point(3, 3);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(758, 73);
            this.groupBox4.TabIndex = 0;
            this.groupBox4.TabStop = false;
            // 
            // buttonShow
            // 
            this.buttonShow.BackColor = System.Drawing.Color.White;
            this.buttonShow.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("buttonShow.BackgroundImage")));
            this.buttonShow.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.buttonShow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.buttonShow.ForeColor = System.Drawing.Color.White;
            this.buttonShow.Location = new System.Drawing.Point(553, 24);
            this.buttonShow.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.buttonShow.Name = "buttonShow";
            this.buttonShow.Size = new System.Drawing.Size(100, 34);
            this.buttonShow.TabIndex = 11;
            this.buttonShow.Text = "Show &All";
            this.buttonShow.UseVisualStyleBackColor = false;
            this.buttonShow.Click += new System.EventHandler(this.buttonShow_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(444, 24);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 10;
            this.BtnProcess.Text = "Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // textBox8
            // 
            this.textBox8.Location = new System.Drawing.Point(133, 31);
            this.textBox8.Name = "textBox8";
            this.textBox8.Size = new System.Drawing.Size(144, 20);
            this.textBox8.TabIndex = 9;
            this.textBox8.DoubleClick += new System.EventHandler(this.textBox8_DoubleClick);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(75, 32);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(55, 15);
            this.label8.TabIndex = 8;
            this.label8.Text = "EntryNO:";
            // 
            // FrmInduction
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(771, 463);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmInduction";
            this.Tag = "Induction Program Schedule ";
            this.Text = "Induction Program Schedule ";
            this.Activated += new System.EventHandler(this.FrmInduction_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmInduction_FormClosing);
            this.Load += new System.EventHandler(this.FrmInduction_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmInduction_KeyPress);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.groupBox3.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GridInduction)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.groupBox5.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatchNo)).EndInit();
            this.groupBox4.ResumeLayout(false);
            this.groupBox4.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtDepartment;
        private System.Windows.Forms.TextBox Textdesignation;
        private System.Windows.Forms.TextBox TxtJoinDt;
        private System.Windows.Forms.TextBox TxtEntryDt;
        private System.Windows.Forms.TextBox Txtcandidate;
        private System.Windows.Forms.TextBox TxtJoinNo;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button Btnsubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.GroupBox groupBox5;
        private System.Windows.Forms.GroupBox groupBox4;
        private System.Windows.Forms.TextBox textBox8;
        private System.Windows.Forms.Label label8;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdBatchNo;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button buttonShow;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.TextBox TxtLocationName;
        private C1.Win.C1FlexGrid.C1FlexGrid GridInduction;
        private System.Windows.Forms.TextBox TxtApproveBy;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.TextBox TxtPrep;
        private System.Windows.Forms.Label label10;
    }
}