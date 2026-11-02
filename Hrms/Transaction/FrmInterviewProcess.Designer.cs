namespace SWOT_MFG
{
    partial class FrmInterviewProcess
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmInterviewProcess));
            this.TabControl1 = new System.Windows.Forms.TabControl();
            this.Add1 = new System.Windows.Forms.TabPage();
            this.groupBox5 = new System.Windows.Forms.GroupBox();
            this.Btnsubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label17 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.TxtDate = new System.Windows.Forms.TextBox();
            this.TxtPosteAt = new System.Windows.Forms.TextBox();
            this.TxtAddress = new System.Windows.Forms.TextBox();
            this.TxtBy = new System.Windows.Forms.TextBox();
            this.TxtEntryDt = new System.Windows.Forms.TextBox();
            this.TxtPost = new System.Windows.Forms.TextBox();
            this.TxtCallLetter = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.TxtCandidate = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.label16 = new System.Windows.Forms.Label();
            this.label15 = new System.Windows.Forms.Label();
            this.label14 = new System.Windows.Forms.Label();
            this.label13 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.TxtRemarks = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.GridProcess = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Edit = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxGrdBatchNo = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.LblEditF1 = new System.Windows.Forms.Label();
            this.TxtEntry1 = new System.Windows.Forms.TextBox();
            this.label12 = new System.Windows.Forms.Label();
            this.buttonShow = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TabControl1.SuspendLayout();
            this.Add1.SuspendLayout();
            this.groupBox5.SuspendLayout();
            this.groupBox4.SuspendLayout();
            this.groupBox3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridProcess)).BeginInit();
            this.Edit.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatchNo)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // TabControl1
            // 
            this.TabControl1.Controls.Add(this.Add1);
            this.TabControl1.Controls.Add(this.Edit);
            this.TabControl1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.TabControl1.Location = new System.Drawing.Point(0, 0);
            this.TabControl1.Name = "TabControl1";
            this.TabControl1.SelectedIndex = 0;
            this.TabControl1.Size = new System.Drawing.Size(822, 470);
            this.TabControl1.TabIndex = 1;
            this.TabControl1.SelectedIndexChanged += new System.EventHandler(this.TabControl1_SelectedIndexChanged);
            // 
            // Add1
            // 
            this.Add1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add1.Controls.Add(this.groupBox5);
            this.Add1.Controls.Add(this.groupBox4);
            this.Add1.Controls.Add(this.groupBox3);
            this.Add1.Location = new System.Drawing.Point(4, 22);
            this.Add1.Name = "Add1";
            this.Add1.Padding = new System.Windows.Forms.Padding(3);
            this.Add1.Size = new System.Drawing.Size(814, 444);
            this.Add1.TabIndex = 0;
            this.Add1.Text = "Add";
            // 
            // groupBox5
            // 
            this.groupBox5.Controls.Add(this.Btnsubmit);
            this.groupBox5.Controls.Add(this.BtnCancel);
            this.groupBox5.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.groupBox5.Location = new System.Drawing.Point(3, 401);
            this.groupBox5.Name = "groupBox5";
            this.groupBox5.Size = new System.Drawing.Size(808, 40);
            this.groupBox5.TabIndex = 7;
            this.groupBox5.TabStop = false;
            this.groupBox5.Enter += new System.EventHandler(this.groupBox5_Enter);
            // 
            // Btnsubmit
            // 
            this.Btnsubmit.BackColor = System.Drawing.Color.White;
            this.Btnsubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnsubmit.BackgroundImage")));
            this.Btnsubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnsubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnsubmit.ForeColor = System.Drawing.Color.White;
            this.Btnsubmit.Location = new System.Drawing.Point(260, 6);
            this.Btnsubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Btnsubmit.Name = "Btnsubmit";
            this.Btnsubmit.Size = new System.Drawing.Size(100, 34);
            this.Btnsubmit.TabIndex = 5;
            this.Btnsubmit.Text = "&Submit";
            this.Btnsubmit.UseVisualStyleBackColor = false;
            this.Btnsubmit.Click += new System.EventHandler(this.Btnsubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(366, 6);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 6;
            this.BtnCancel.Text = "Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // groupBox4
            // 
            this.groupBox4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox4.Controls.Add(this.TxtAccYear);
            this.groupBox4.Controls.Add(this.TxtLocationName);
            this.groupBox4.Controls.Add(this.TxtLocationCode);
            this.groupBox4.Controls.Add(this.label17);
            this.groupBox4.Controls.Add(this.DTP2);
            this.groupBox4.Controls.Add(this.dateTimePicker1);
            this.groupBox4.Controls.Add(this.TxtDate);
            this.groupBox4.Controls.Add(this.TxtPosteAt);
            this.groupBox4.Controls.Add(this.TxtAddress);
            this.groupBox4.Controls.Add(this.TxtBy);
            this.groupBox4.Controls.Add(this.TxtEntryDt);
            this.groupBox4.Controls.Add(this.TxtPost);
            this.groupBox4.Controls.Add(this.TxtCallLetter);
            this.groupBox4.Controls.Add(this.TxtEntryNo);
            this.groupBox4.Controls.Add(this.TxtCandidate);
            this.groupBox4.Controls.Add(this.label9);
            this.groupBox4.Controls.Add(this.label8);
            this.groupBox4.Controls.Add(this.label7);
            this.groupBox4.Controls.Add(this.label6);
            this.groupBox4.Controls.Add(this.label5);
            this.groupBox4.Controls.Add(this.label4);
            this.groupBox4.Controls.Add(this.label3);
            this.groupBox4.Controls.Add(this.label2);
            this.groupBox4.Controls.Add(this.label1);
            this.groupBox4.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox4.Location = new System.Drawing.Point(3, 3);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(808, 144);
            this.groupBox4.TabIndex = 2;
            this.groupBox4.TabStop = false;
            this.groupBox4.Enter += new System.EventHandler(this.groupBox4_Enter);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.Location = new System.Drawing.Point(184, 40);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(135, 20);
            this.TxtAccYear.TabIndex = 56;
            this.TxtAccYear.TextChanged += new System.EventHandler(this.TxtAccYear_TextChanged);
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.Location = new System.Drawing.Point(216, 16);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(103, 20);
            this.TxtLocationName.TabIndex = 55;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.Location = new System.Drawing.Point(122, 16);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(94, 20);
            this.TxtLocationCode.TabIndex = 54;
            // 
            // label17
            // 
            this.label17.AutoSize = true;
            this.label17.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label17.Location = new System.Drawing.Point(54, 18);
            this.label17.Name = "label17";
            this.label17.Size = new System.Drawing.Size(65, 16);
            this.label17.TabIndex = 53;
            this.label17.Text = "Location :";
            this.label17.Click += new System.EventHandler(this.label17_Click);
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(579, 39);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(20, 20);
            this.DTP2.TabIndex = 52;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(578, 17);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(20, 20);
            this.dateTimePicker1.TabIndex = 51;
            // 
            // TxtDate
            // 
            this.TxtDate.Location = new System.Drawing.Point(496, 39);
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(89, 20);
            this.TxtDate.TabIndex = 18;
            // 
            // TxtPosteAt
            // 
            this.TxtPosteAt.Location = new System.Drawing.Point(495, 109);
            this.TxtPosteAt.Name = "TxtPosteAt";
            this.TxtPosteAt.Size = new System.Drawing.Size(157, 20);
            this.TxtPosteAt.TabIndex = 17;
            // 
            // TxtAddress
            // 
            this.TxtAddress.Location = new System.Drawing.Point(120, 112);
            this.TxtAddress.Name = "TxtAddress";
            this.TxtAddress.Size = new System.Drawing.Size(197, 20);
            this.TxtAddress.TabIndex = 16;
            // 
            // TxtBy
            // 
            this.TxtBy.Location = new System.Drawing.Point(495, 62);
            this.TxtBy.Name = "TxtBy";
            this.TxtBy.Size = new System.Drawing.Size(157, 20);
            this.TxtBy.TabIndex = 15;
            // 
            // TxtEntryDt
            // 
            this.TxtEntryDt.Location = new System.Drawing.Point(496, 16);
            this.TxtEntryDt.Name = "TxtEntryDt";
            this.TxtEntryDt.Size = new System.Drawing.Size(100, 20);
            this.TxtEntryDt.TabIndex = 14;
            // 
            // TxtPost
            // 
            this.TxtPost.Location = new System.Drawing.Point(495, 86);
            this.TxtPost.Name = "TxtPost";
            this.TxtPost.Size = new System.Drawing.Size(156, 20);
            this.TxtPost.TabIndex = 13;
            this.TxtPost.TextChanged += new System.EventHandler(this.TxtPost_TextChanged);
            // 
            // TxtCallLetter
            // 
            this.TxtCallLetter.Location = new System.Drawing.Point(120, 64);
            this.TxtCallLetter.Name = "TxtCallLetter";
            this.TxtCallLetter.Size = new System.Drawing.Size(198, 20);
            this.TxtCallLetter.TabIndex = 12;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.Location = new System.Drawing.Point(121, 40);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.Size = new System.Drawing.Size(64, 20);
            this.TxtEntryNo.TabIndex = 11;
            this.TxtEntryNo.TextChanged += new System.EventHandler(this.TxtEntryNo_TextChanged);
            // 
            // TxtCandidate
            // 
            this.TxtCandidate.Location = new System.Drawing.Point(120, 88);
            this.TxtCandidate.Name = "TxtCandidate";
            this.TxtCandidate.Size = new System.Drawing.Size(197, 20);
            this.TxtCandidate.TabIndex = 9;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(382, 109);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(115, 16);
            this.label9.TabIndex = 8;
            this.label9.Text = " To Be Posted At :";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(412, 63);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(85, 16);
            this.label8.TabIndex = 7;
            this.label8.Text = "Interview By :";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(395, 41);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(102, 16);
            this.label7.TabIndex = 6;
            this.label7.Text = "Call Letter Date:";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(424, 18);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(73, 16);
            this.label6.TabIndex = 5;
            this.label6.Text = "EntryDate :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(456, 85);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(41, 16);
            this.label5.TabIndex = 4;
            this.label5.Text = "Post :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(50, 113);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(68, 16);
            this.label4.TabIndex = 3;
            this.label4.Text = "Address  :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(6, 90);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(116, 16);
            this.label3.TabIndex = 2;
            this.label3.Text = "Candidate Name :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(27, 67);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(94, 16);
            this.label2.TabIndex = 1;
            this.label2.Text = "Call Letter No :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(57, 43);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(62, 16);
            this.label1.TabIndex = 0;
            this.label1.Text = "EntryNo :";
            // 
            // groupBox3
            // 
            this.groupBox3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox3.Controls.Add(this.label16);
            this.groupBox3.Controls.Add(this.label15);
            this.groupBox3.Controls.Add(this.label14);
            this.groupBox3.Controls.Add(this.label13);
            this.groupBox3.Controls.Add(this.label11);
            this.groupBox3.Controls.Add(this.TxtRemarks);
            this.groupBox3.Controls.Add(this.label10);
            this.groupBox3.Controls.Add(this.GridProcess);
            this.groupBox3.Location = new System.Drawing.Point(8, 146);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(797, 254);
            this.groupBox3.TabIndex = 1;
            this.groupBox3.TabStop = false;
            // 
            // label16
            // 
            this.label16.AutoSize = true;
            this.label16.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label16.Location = new System.Drawing.Point(398, 232);
            this.label16.Name = "label16";
            this.label16.Size = new System.Drawing.Size(73, 16);
            this.label16.TabIndex = 59;
            this.label16.Text = "C-Average";
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.Location = new System.Drawing.Point(336, 232);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(55, 16);
            this.label15.TabIndex = 58;
            this.label15.Text = "B-Good";
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.Location = new System.Drawing.Point(487, 232);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(51, 16);
            this.label14.TabIndex = 57;
            this.label14.Text = "D-Poor";
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.Location = new System.Drawing.Point(252, 232);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(75, 16);
            this.label13.TabIndex = 56;
            this.label13.Text = "A-Excellent";
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.Location = new System.Drawing.Point(183, 232);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(49, 16);
            this.label11.TabIndex = 55;
            this.label11.Text = "Grade:";
            // 
            // TxtRemarks
            // 
            this.TxtRemarks.Location = new System.Drawing.Point(255, 207);
            this.TxtRemarks.Name = "TxtRemarks";
            this.TxtRemarks.Size = new System.Drawing.Size(392, 20);
            this.TxtRemarks.TabIndex = 54;
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(11, 208);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(241, 16);
            this.label10.TabIndex = 53;
            this.label10.Text = "Recommendation/Over All Impression :";
            // 
            // GridProcess
            // 
            this.GridProcess.BackColor = System.Drawing.Color.White;
            this.GridProcess.ColumnInfo = resources.GetString("GridProcess.ColumnInfo");
            this.GridProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridProcess.Location = new System.Drawing.Point(0, 6);
            this.GridProcess.Name = "GridProcess";
            this.GridProcess.Rows.Count = 2;
            this.GridProcess.Rows.DefaultSize = 20;
            this.GridProcess.Size = new System.Drawing.Size(804, 196);
            this.GridProcess.StyleInfo = resources.GetString("GridProcess.StyleInfo");
            this.GridProcess.TabIndex = 52;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.groupBox2);
            this.Edit.Controls.Add(this.groupBox1);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(814, 444);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.FlxGrdBatchNo);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.groupBox2.Location = new System.Drawing.Point(3, 76);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(808, 365);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FlxGrdBatchNo
            // 
            this.FlxGrdBatchNo.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Rows;
            this.FlxGrdBatchNo.AutoGenerateColumns = false;
            this.FlxGrdBatchNo.ColumnInfo = resources.GetString("FlxGrdBatchNo.ColumnInfo");
            this.FlxGrdBatchNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdBatchNo.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdBatchNo.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdBatchNo.Location = new System.Drawing.Point(6, 12);
            this.FlxGrdBatchNo.Name = "FlxGrdBatchNo";
            this.FlxGrdBatchNo.Rows.Count = 2;
            this.FlxGrdBatchNo.Rows.DefaultSize = 20;
            this.FlxGrdBatchNo.Size = new System.Drawing.Size(782, 356);
            this.FlxGrdBatchNo.StyleInfo = resources.GetString("FlxGrdBatchNo.StyleInfo");
            this.FlxGrdBatchNo.TabIndex = 10;
            this.FlxGrdBatchNo.Tag = "";
            this.FlxGrdBatchNo.Click += new System.EventHandler(this.FlxGrdBatchNo_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.LblEditF1);
            this.groupBox1.Controls.Add(this.TxtEntry1);
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.buttonShow);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(808, 67);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // LblEditF1
            // 
            this.LblEditF1.AutoSize = true;
            this.LblEditF1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEditF1.ForeColor = System.Drawing.Color.Blue;
            this.LblEditF1.Location = new System.Drawing.Point(274, 33);
            this.LblEditF1.Name = "LblEditF1";
            this.LblEditF1.Size = new System.Drawing.Size(105, 15);
            this.LblEditF1.TabIndex = 13;
            this.LblEditF1.Text = "Press F1 For Help";
            this.LblEditF1.Visible = false;
            // 
            // TxtEntry1
            // 
            this.TxtEntry1.Location = new System.Drawing.Point(119, 31);
            this.TxtEntry1.Name = "TxtEntry1";
            this.TxtEntry1.Size = new System.Drawing.Size(154, 20);
            this.TxtEntry1.TabIndex = 12;
            this.TxtEntry1.DoubleClick += new System.EventHandler(this.TxtEntry1_DoubleClick);
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.Location = new System.Drawing.Point(60, 33);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(56, 15);
            this.label12.TabIndex = 5;
            this.label12.Text = "EntryNo :";
            // 
            // buttonShow
            // 
            this.buttonShow.BackColor = System.Drawing.Color.White;
            this.buttonShow.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("buttonShow.BackgroundImage")));
            this.buttonShow.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.buttonShow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.buttonShow.ForeColor = System.Drawing.Color.White;
            this.buttonShow.Location = new System.Drawing.Point(576, 24);
            this.buttonShow.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.buttonShow.Name = "buttonShow";
            this.buttonShow.Size = new System.Drawing.Size(100, 34);
            this.buttonShow.TabIndex = 4;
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
            this.BtnProcess.Location = new System.Drawing.Point(470, 24);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 3;
            this.BtnProcess.Text = "Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // FrmInterviewProcess
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(822, 470);
            this.Controls.Add(this.TabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmInterviewProcess";
            this.Tag = "InterviewProcess";
            this.Text = "InterviewProcess";
            this.Activated += new System.EventHandler(this.FrmInterviewProcess_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmInterviewProcess_FormClosing);
            this.Load += new System.EventHandler(this.FrmInterviewProcess_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmInterviewProcess_KeyPress);
            this.TabControl1.ResumeLayout(false);
            this.Add1.ResumeLayout(false);
            this.groupBox5.ResumeLayout(false);
            this.groupBox4.ResumeLayout(false);
            this.groupBox4.PerformLayout();
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridProcess)).EndInit();
            this.Edit.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatchNo)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TabControl1;
        private System.Windows.Forms.TabPage Add1;
        private System.Windows.Forms.GroupBox groupBox5;
        private System.Windows.Forms.Button Btnsubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.GroupBox groupBox4;
        private System.Windows.Forms.TextBox TxtDate;
        private System.Windows.Forms.TextBox TxtPosteAt;
        private System.Windows.Forms.TextBox TxtAddress;
        private System.Windows.Forms.TextBox TxtBy;
        private System.Windows.Forms.TextBox TxtEntryDt;
        private System.Windows.Forms.TextBox TxtPost;
        private System.Windows.Forms.TextBox TxtCallLetter;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.TextBox TxtCandidate;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.GroupBox groupBox3;
        private C1.Win.C1FlexGrid.C1FlexGrid GridProcess;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdBatchNo;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label LblEditF1;
        private System.Windows.Forms.TextBox TxtEntry1;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Button buttonShow;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox TxtRemarks;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.Label label15;
        private System.Windows.Forms.Label label16;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label17;
        private System.Windows.Forms.TextBox TxtAccYear;
    }
}