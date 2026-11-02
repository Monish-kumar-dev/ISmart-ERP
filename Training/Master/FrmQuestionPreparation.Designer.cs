namespace SWOT_MFG
{
    partial class FrmQuestionPreparation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmQuestionPreparation));
            this.TbCntrl = new System.Windows.Forms.TabControl();
            this.TbAdd = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.BtnRefresh = new System.Windows.Forms.PictureBox();
            this.label14 = new System.Windows.Forms.Label();
            this.label15 = new System.Windows.Forms.Label();
            this.TxtExamTime = new System.Windows.Forms.TextBox();
            this.label16 = new System.Windows.Forms.Label();
            this.LblEntryNo = new System.Windows.Forms.Label();
            this.TxtQuestionNo = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.CmbQuestionType = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtPrgmName = new System.Windows.Forms.TextBox();
            this.CmbSType = new System.Windows.Forms.ComboBox();
            this.LblHlp = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.TxtMark = new System.Windows.Forms.TextBox();
            this.TxtOpCode = new System.Windows.Forms.TextBox();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtQMark = new System.Windows.Forms.TextBox();
            this.label13 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtQuestionDescription = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtA = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtB = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtD = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.CmbCorrectAnswer = new System.Windows.Forms.ComboBox();
            this.TxtC = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.TbEdit = new System.Windows.Forms.TabPage();
            this.BtnGet = new System.Windows.Forms.Button();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.LblTo = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblFr = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnShow = new System.Windows.Forms.Button();
            this.FlxParticipants = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblSHlp = new System.Windows.Forms.Label();
            this.TxtSEntryNo = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.label17 = new System.Windows.Forms.Label();
            this.TxtQuestion = new System.Windows.Forms.TextBox();
            this.label18 = new System.Windows.Forms.Label();
            this.TbCntrl.SuspendLayout();
            this.TbAdd.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.BtnRefresh)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.TbEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxParticipants)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCntrl
            // 
            this.TbCntrl.Controls.Add(this.TbAdd);
            this.TbCntrl.Controls.Add(this.TbEdit);
            this.TbCntrl.Dock = System.Windows.Forms.DockStyle.Fill;
            this.TbCntrl.Location = new System.Drawing.Point(0, 0);
            this.TbCntrl.Name = "TbCntrl";
            this.TbCntrl.SelectedIndex = 0;
            this.TbCntrl.Size = new System.Drawing.Size(745, 406);
            this.TbCntrl.TabIndex = 0;
            this.TbCntrl.SelectedIndexChanged += new System.EventHandler(this.TbCntrl_SelectedIndexChanged);
            // 
            // TbAdd
            // 
            this.TbAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbAdd.Controls.Add(this.groupBox2);
            this.TbAdd.Controls.Add(this.groupBox1);
            this.TbAdd.Controls.Add(this.BtnSubmit);
            this.TbAdd.Controls.Add(this.BtnCancel);
            this.TbAdd.Location = new System.Drawing.Point(4, 22);
            this.TbAdd.Name = "TbAdd";
            this.TbAdd.Padding = new System.Windows.Forms.Padding(3);
            this.TbAdd.Size = new System.Drawing.Size(737, 380);
            this.TbAdd.TabIndex = 0;
            this.TbAdd.Text = "Add";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.label17);
            this.groupBox2.Controls.Add(this.TxtQuestion);
            this.groupBox2.Controls.Add(this.label18);
            this.groupBox2.Controls.Add(this.BtnRefresh);
            this.groupBox2.Controls.Add(this.label14);
            this.groupBox2.Controls.Add(this.label15);
            this.groupBox2.Controls.Add(this.TxtExamTime);
            this.groupBox2.Controls.Add(this.label16);
            this.groupBox2.Controls.Add(this.LblEntryNo);
            this.groupBox2.Controls.Add(this.TxtQuestionNo);
            this.groupBox2.Controls.Add(this.label1);
            this.groupBox2.Controls.Add(this.CmbQuestionType);
            this.groupBox2.Controls.Add(this.label3);
            this.groupBox2.Controls.Add(this.TxtPrgmName);
            this.groupBox2.Controls.Add(this.CmbSType);
            this.groupBox2.Controls.Add(this.LblHlp);
            this.groupBox2.Controls.Add(this.label12);
            this.groupBox2.Controls.Add(this.label11);
            this.groupBox2.Controls.Add(this.TxtMark);
            this.groupBox2.Controls.Add(this.TxtOpCode);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox2.Location = new System.Drawing.Point(3, 3);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(731, 135);
            this.groupBox2.TabIndex = 40;
            this.groupBox2.TabStop = false;
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.Image = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.Image")));
            this.BtnRefresh.Location = new System.Drawing.Point(349, 32);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(32, 33);
            this.BtnRefresh.TabIndex = 19790;
            this.BtnRefresh.TabStop = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.ForeColor = System.Drawing.Color.Blue;
            this.label14.Location = new System.Drawing.Point(507, 61);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(36, 15);
            this.label14.TabIndex = 19789;
            this.label14.Text = "(min)";
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.ForeColor = System.Drawing.Color.Blue;
            this.label15.Location = new System.Drawing.Point(690, 46);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(16, 15);
            this.label15.TabIndex = 19788;
            this.label15.Text = "* ";
            // 
            // TxtExamTime
            // 
            this.TxtExamTime.BackColor = System.Drawing.Color.White;
            this.TxtExamTime.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtExamTime.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtExamTime.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtExamTime.Location = new System.Drawing.Point(553, 44);
            this.TxtExamTime.Margin = new System.Windows.Forms.Padding(4);
            this.TxtExamTime.Name = "TxtExamTime";
            this.TxtExamTime.Size = new System.Drawing.Size(129, 21);
            this.TxtExamTime.TabIndex = 19787;
            this.TxtExamTime.TabStop = false;
            this.TxtExamTime.Tag = "S Exam Time";
            this.TxtExamTime.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtExamTime_KeyPress);
            this.TxtExamTime.Validated += new System.EventHandler(this.TxtExamTime_Validated);
            // 
            // label16
            // 
            this.label16.AutoSize = true;
            this.label16.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label16.ForeColor = System.Drawing.Color.Black;
            this.label16.Location = new System.Drawing.Point(450, 44);
            this.label16.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label16.Name = "label16";
            this.label16.Size = new System.Drawing.Size(95, 15);
            this.label16.TabIndex = 19786;
            this.label16.Text = "Exam Duration :";
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.Location = new System.Drawing.Point(43, 16);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(81, 15);
            this.LblEntryNo.TabIndex = 1;
            this.LblEntryNo.Text = "Question No :";
            // 
            // TxtQuestionNo
            // 
            this.TxtQuestionNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtQuestionNo.Enabled = false;
            this.TxtQuestionNo.Location = new System.Drawing.Point(128, 15);
            this.TxtQuestionNo.Name = "TxtQuestionNo";
            this.TxtQuestionNo.ReadOnly = true;
            this.TxtQuestionNo.Size = new System.Drawing.Size(142, 20);
            this.TxtQuestionNo.TabIndex = 2;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(454, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(91, 15);
            this.label1.TabIndex = 3;
            this.label1.Text = "Question Type :";
            // 
            // CmbQuestionType
            // 
            this.CmbQuestionType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbQuestionType.FormattingEnabled = true;
            this.CmbQuestionType.Items.AddRange(new object[] {
            "Objective",
            "Theory"});
            this.CmbQuestionType.Location = new System.Drawing.Point(552, 14);
            this.CmbQuestionType.Name = "CmbQuestionType";
            this.CmbQuestionType.Size = new System.Drawing.Size(121, 21);
            this.CmbQuestionType.TabIndex = 4;
            this.CmbQuestionType.Tag = "S Question Type";
            this.CmbQuestionType.SelectedIndexChanged += new System.EventHandler(this.CmbQuestionType_SelectedIndexChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(26, 75);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(98, 15);
            this.label3.TabIndex = 15;
            this.label3.Text = "Program Name :";
            // 
            // TxtPrgmName
            // 
            this.TxtPrgmName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPrgmName.Location = new System.Drawing.Point(128, 75);
            this.TxtPrgmName.Name = "TxtPrgmName";
            this.TxtPrgmName.Size = new System.Drawing.Size(244, 20);
            this.TxtPrgmName.TabIndex = 16;
            this.TxtPrgmName.Tag = "S Program Name";
            this.TxtPrgmName.DoubleClick += new System.EventHandler(this.TxtPrgmName_DoubleClick);
            this.TxtPrgmName.Enter += new System.EventHandler(this.TxtPrgmName_Enter);
            this.TxtPrgmName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPrgmName_KeyDown);
            this.TxtPrgmName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPrgmName_KeyPress);
            this.TxtPrgmName.Leave += new System.EventHandler(this.TxtPrgmName_Leave);
            // 
            // CmbSType
            // 
            this.CmbSType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbSType.FormattingEnabled = true;
            this.CmbSType.Items.AddRange(new object[] {
            "Level",
            "Training"});
            this.CmbSType.Location = new System.Drawing.Point(128, 44);
            this.CmbSType.Name = "CmbSType";
            this.CmbSType.Size = new System.Drawing.Size(142, 21);
            this.CmbSType.TabIndex = 34;
            this.CmbSType.Tag = "S Type";
            this.CmbSType.SelectedIndexChanged += new System.EventHandler(this.CmbSType_SelectedIndexChanged);
            // 
            // LblHlp
            // 
            this.LblHlp.AutoSize = true;
            this.LblHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblHlp.Location = new System.Drawing.Point(378, 79);
            this.LblHlp.Name = "LblHlp";
            this.LblHlp.Size = new System.Drawing.Size(48, 13);
            this.LblHlp.TabIndex = 17;
            this.LblHlp.Text = "Press F1";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.Location = new System.Drawing.Point(85, 45);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(39, 15);
            this.label12.TabIndex = 33;
            this.label12.Text = "Type :";
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.Location = new System.Drawing.Point(504, 76);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(41, 15);
            this.label11.TabIndex = 31;
            this.label11.Text = "Mark :";
            // 
            // TxtMark
            // 
            this.TxtMark.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMark.Location = new System.Drawing.Point(553, 74);
            this.TxtMark.Name = "TxtMark";
            this.TxtMark.Size = new System.Drawing.Size(129, 20);
            this.TxtMark.TabIndex = 32;
            this.TxtMark.Tag = "S Mark";
            this.TxtMark.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMark_KeyPress);
            this.TxtMark.Validated += new System.EventHandler(this.TxtMark_Validated);
            // 
            // TxtOpCode
            // 
            this.TxtOpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOpCode.Location = new System.Drawing.Point(128, 75);
            this.TxtOpCode.Name = "TxtOpCode";
            this.TxtOpCode.Size = new System.Drawing.Size(132, 20);
            this.TxtOpCode.TabIndex = 36;
            this.TxtOpCode.Tag = "S Program Name";
            this.TxtOpCode.Visible = false;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TxtQMark);
            this.groupBox1.Controls.Add(this.label13);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtQuestionDescription);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.TxtA);
            this.groupBox1.Controls.Add(this.label7);
            this.groupBox1.Controls.Add(this.TxtB);
            this.groupBox1.Controls.Add(this.label8);
            this.groupBox1.Controls.Add(this.TxtD);
            this.groupBox1.Controls.Add(this.label9);
            this.groupBox1.Controls.Add(this.CmbCorrectAnswer);
            this.groupBox1.Controls.Add(this.TxtC);
            this.groupBox1.Location = new System.Drawing.Point(3, 135);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(728, 194);
            this.groupBox1.TabIndex = 39;
            this.groupBox1.TabStop = false;
            // 
            // TxtQMark
            // 
            this.TxtQMark.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtQMark.Location = new System.Drawing.Point(635, 19);
            this.TxtQMark.Name = "TxtQMark";
            this.TxtQMark.Size = new System.Drawing.Size(92, 20);
            this.TxtQMark.TabIndex = 37;
            this.TxtQMark.Tag = "S Question Mark";
            this.TxtQMark.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox1_KeyPress);
            this.TxtQMark.Validating += new System.ComponentModel.CancelEventHandler(this.TxtQMark_Validating);
            this.TxtQMark.Validated += new System.EventHandler(this.TxtQMark_Validated);
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.Location = new System.Drawing.Point(577, 20);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(53, 15);
            this.label13.TabIndex = 37;
            this.label13.Text = "Q.Mark :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(5, 16);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(127, 15);
            this.label2.TabIndex = 5;
            this.label2.Text = "Question Description :";
            // 
            // TxtQuestionDescription
            // 
            this.TxtQuestionDescription.Location = new System.Drawing.Point(136, 15);
            this.TxtQuestionDescription.Multiline = true;
            this.TxtQuestionDescription.Name = "TxtQuestionDescription";
            this.TxtQuestionDescription.Size = new System.Drawing.Size(435, 61);
            this.TxtQuestionDescription.TabIndex = 6;
            this.TxtQuestionDescription.Tag = "S Question Description";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(77, 91);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(55, 15);
            this.label4.TabIndex = 18;
            this.label4.Text = "Options :";
            this.label4.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(37, 131);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(95, 15);
            this.label5.TabIndex = 19;
            this.label5.Text = "Correct Answer :";
            this.label5.Visible = false;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(136, 94);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(20, 13);
            this.label6.TabIndex = 20;
            this.label6.Text = "A).";
            this.label6.Visible = false;
            // 
            // TxtA
            // 
            this.TxtA.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtA.Location = new System.Drawing.Point(160, 91);
            this.TxtA.Name = "TxtA";
            this.TxtA.Size = new System.Drawing.Size(106, 20);
            this.TxtA.TabIndex = 21;
            this.TxtA.Visible = false;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(288, 95);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(20, 13);
            this.label7.TabIndex = 22;
            this.label7.Text = "B).";
            this.label7.Visible = false;
            // 
            // TxtB
            // 
            this.TxtB.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtB.Location = new System.Drawing.Point(312, 92);
            this.TxtB.Name = "TxtB";
            this.TxtB.Size = new System.Drawing.Size(106, 20);
            this.TxtB.TabIndex = 23;
            this.TxtB.Visible = false;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(592, 96);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(21, 13);
            this.label8.TabIndex = 24;
            this.label8.Text = "D).";
            this.label8.Visible = false;
            // 
            // TxtD
            // 
            this.TxtD.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtD.Location = new System.Drawing.Point(617, 93);
            this.TxtD.Name = "TxtD";
            this.TxtD.Size = new System.Drawing.Size(106, 20);
            this.TxtD.TabIndex = 25;
            this.TxtD.Visible = false;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Location = new System.Drawing.Point(444, 95);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(20, 13);
            this.label9.TabIndex = 26;
            this.label9.Text = "C).";
            this.label9.Visible = false;
            // 
            // CmbCorrectAnswer
            // 
            this.CmbCorrectAnswer.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbCorrectAnswer.FormattingEnabled = true;
            this.CmbCorrectAnswer.Items.AddRange(new object[] {
            "A",
            "B",
            "C",
            "D"});
            this.CmbCorrectAnswer.Location = new System.Drawing.Point(157, 131);
            this.CmbCorrectAnswer.Name = "CmbCorrectAnswer";
            this.CmbCorrectAnswer.Size = new System.Drawing.Size(54, 21);
            this.CmbCorrectAnswer.TabIndex = 28;
            this.CmbCorrectAnswer.Visible = false;
            // 
            // TxtC
            // 
            this.TxtC.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtC.Location = new System.Drawing.Point(468, 92);
            this.TxtC.Name = "TxtC";
            this.TxtC.Size = new System.Drawing.Size(106, 20);
            this.TxtC.TabIndex = 27;
            this.TxtC.Visible = false;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(289, 344);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 29;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(372, 344);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 30;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TbEdit
            // 
            this.TbEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbEdit.Controls.Add(this.BtnGet);
            this.TbEdit.Controls.Add(this.DTP2);
            this.TbEdit.Controls.Add(this.LblTo);
            this.TbEdit.Controls.Add(this.DTP1);
            this.TbEdit.Controls.Add(this.LblFr);
            this.TbEdit.Controls.Add(this.button1);
            this.TbEdit.Controls.Add(this.BtnShow);
            this.TbEdit.Controls.Add(this.FlxParticipants);
            this.TbEdit.Controls.Add(this.LblSHlp);
            this.TbEdit.Controls.Add(this.TxtSEntryNo);
            this.TbEdit.Controls.Add(this.label10);
            this.TbEdit.Location = new System.Drawing.Point(4, 22);
            this.TbEdit.Name = "TbEdit";
            this.TbEdit.Padding = new System.Windows.Forms.Padding(3);
            this.TbEdit.Size = new System.Drawing.Size(737, 353);
            this.TbEdit.TabIndex = 1;
            this.TbEdit.Text = "Edit";
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(632, 12);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 19756;
            this.BtnGet.Text = "&Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // DTP2
            // 
            this.DTP2.CustomFormat = "dd/MMM/yyyy";
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP2.Location = new System.Drawing.Point(358, 46);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(106, 20);
            this.DTP2.TabIndex = 19754;
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(322, 48);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(30, 15);
            this.LblTo.TabIndex = 19755;
            this.LblTo.Text = "To : ";
            // 
            // DTP1
            // 
            this.DTP1.CustomFormat = "dd/MMM/yyyy";
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP1.Location = new System.Drawing.Point(174, 46);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(106, 20);
            this.DTP1.TabIndex = 19752;
            // 
            // LblFr
            // 
            this.LblFr.AutoSize = true;
            this.LblFr.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFr.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFr.Location = new System.Drawing.Point(123, 48);
            this.LblFr.Name = "LblFr";
            this.LblFr.Size = new System.Drawing.Size(45, 15);
            this.LblFr.TabIndex = 19753;
            this.LblFr.Text = "From : ";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(551, 12);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 19751;
            this.button1.Text = "C&lear";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnShow
            // 
            this.BtnShow.BackColor = System.Drawing.Color.White;
            this.BtnShow.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShow.BackgroundImage")));
            this.BtnShow.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShow.ForeColor = System.Drawing.Color.White;
            this.BtnShow.Location = new System.Drawing.Point(470, 12);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(75, 30);
            this.BtnShow.TabIndex = 19750;
            this.BtnShow.Text = "&All";
            this.BtnShow.UseVisualStyleBackColor = false;
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // FlxParticipants
            // 
            this.FlxParticipants.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Both;
            this.FlxParticipants.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlxParticipants.ColumnInfo = resources.GetString("FlxParticipants.ColumnInfo");
            this.FlxParticipants.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxParticipants.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxParticipants.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxParticipants.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxParticipants.Location = new System.Drawing.Point(16, 76);
            this.FlxParticipants.Name = "FlxParticipants";
            this.FlxParticipants.Rows.Count = 2;
            this.FlxParticipants.Rows.DefaultSize = 20;
            this.FlxParticipants.Rows.MaxSize = 40;
            this.FlxParticipants.Rows.MinSize = 20;
            this.FlxParticipants.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlxParticipants.ShowCursor = true;
            this.FlxParticipants.Size = new System.Drawing.Size(704, 232);
            this.FlxParticipants.StyleInfo = resources.GetString("FlxParticipants.StyleInfo");
            this.FlxParticipants.TabIndex = 19749;
            this.FlxParticipants.Tag = "";
            this.FlxParticipants.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxParticipants_MouseClick);
            // 
            // LblSHlp
            // 
            this.LblSHlp.AutoSize = true;
            this.LblSHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblSHlp.Location = new System.Drawing.Point(416, 22);
            this.LblSHlp.Name = "LblSHlp";
            this.LblSHlp.Size = new System.Drawing.Size(48, 13);
            this.LblSHlp.TabIndex = 19748;
            this.LblSHlp.Text = "Press F1";
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Location = new System.Drawing.Point(174, 18);
            this.TxtSEntryNo.Name = "TxtSEntryNo";
            this.TxtSEntryNo.ReadOnly = true;
            this.TxtSEntryNo.Size = new System.Drawing.Size(238, 20);
            this.TxtSEntryNo.TabIndex = 19747;
            this.TxtSEntryNo.DoubleClick += new System.EventHandler(this.TxtSEntryNo_DoubleClick);
            this.TxtSEntryNo.Enter += new System.EventHandler(this.TxtSEntryNo_Enter);
            this.TxtSEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEntryNo_KeyDown);
            this.TxtSEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEntryNo_KeyPress);
            this.TxtSEntryNo.Leave += new System.EventHandler(this.TxtSEntryNo_Leave);
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(87, 18);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(81, 15);
            this.label10.TabIndex = 19746;
            this.label10.Text = "Question No :";
            // 
            // label17
            // 
            this.label17.AutoSize = true;
            this.label17.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label17.Location = new System.Drawing.Point(12, 102);
            this.label17.Name = "label17";
            this.label17.Size = new System.Drawing.Size(112, 15);
            this.label17.TabIndex = 19791;
            this.label17.Text = "Type Of Questions :";
            // 
            // TxtQuestion
            // 
            this.TxtQuestion.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtQuestion.Location = new System.Drawing.Point(128, 101);
            this.TxtQuestion.Name = "TxtQuestion";
            this.TxtQuestion.Size = new System.Drawing.Size(244, 20);
            this.TxtQuestion.TabIndex = 19792;
            this.TxtQuestion.Tag = "";
            this.TxtQuestion.DoubleClick += new System.EventHandler(this.TxtQuestion_DoubleClick);
            this.TxtQuestion.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtQuestion_KeyDown);
            this.TxtQuestion.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtQuestion_KeyPress);
            // 
            // label18
            // 
            this.label18.AutoSize = true;
            this.label18.ForeColor = System.Drawing.Color.Blue;
            this.label18.Location = new System.Drawing.Point(378, 105);
            this.label18.Name = "label18";
            this.label18.Size = new System.Drawing.Size(48, 13);
            this.label18.TabIndex = 19793;
            this.label18.Text = "Press F1";
            // 
            // FrmQuestionPreparation
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(745, 406);
            this.Controls.Add(this.TbCntrl);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmQuestionPreparation";
            this.Text = "Question Preparation";
            this.Load += new System.EventHandler(this.FrmQuestionPreparation_Load);
            this.TbCntrl.ResumeLayout(false);
            this.TbAdd.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.BtnRefresh)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.TbEdit.ResumeLayout(false);
            this.TbEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxParticipants)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCntrl;
        private System.Windows.Forms.TabPage TbAdd;
        private System.Windows.Forms.TabPage TbEdit;
        private System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.TextBox TxtQuestionNo;
        private System.Windows.Forms.TextBox TxtQuestionDescription;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox CmbQuestionType;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbCorrectAnswer;
        private System.Windows.Forms.TextBox TxtC;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.TextBox TxtD;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox TxtB;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.TextBox TxtA;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label LblHlp;
        private System.Windows.Forms.TextBox TxtPrgmName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblFr;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnShow;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxParticipants;
        private System.Windows.Forms.Label LblSHlp;
        private System.Windows.Forms.TextBox TxtSEntryNo;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.TextBox TxtMark;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.ComboBox CmbSType;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.TextBox TxtOpCode;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtQMark;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.Label label15;
        private System.Windows.Forms.TextBox TxtExamTime;
        private System.Windows.Forms.Label label16;
        private System.Windows.Forms.PictureBox BtnRefresh;
        private System.Windows.Forms.Label label17;
        private System.Windows.Forms.TextBox TxtQuestion;
        private System.Windows.Forms.Label label18;
    }
}