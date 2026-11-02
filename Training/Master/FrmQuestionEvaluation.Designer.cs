namespace SWOT_MFG
{
    partial class FrmQuestionEvaluation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmQuestionEvaluation));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.FlxQuestion = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.label8 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtTotalMarks = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtEmpName = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtBatchNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.LblHlp = new System.Windows.Forms.Label();
            this.TxtPrgmName = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.DTPEnt = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtAccyear = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.LblEntryNo = new System.Windows.Forms.Label();
            this.TxtEmpCode = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.LblEvaluatedQuestion = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.LblQuestionNo = new System.Windows.Forms.Label();
            this.ChkCorrect = new System.Windows.Forms.CheckBox();
            this.ChkWrong = new System.Windows.Forms.CheckBox();
            this.LblOverAllMarks = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.lblTotQuestionMarks = new System.Windows.Forms.Label();
            this.label10 = new System.Windows.Forms.Label();
            this.LblMark = new System.Windows.Forms.Label();
            this.TxtMark = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtAnswers = new System.Windows.Forms.TextBox();
            this.lblQuestionDescription = new System.Windows.Forms.Label();
            this.GrpOption = new System.Windows.Forms.GroupBox();
            this.OptionD = new System.Windows.Forms.RadioButton();
            this.OptionC = new System.Windows.Forms.RadioButton();
            this.OptionB = new System.Windows.Forms.RadioButton();
            this.OptionA = new System.Windows.Forms.RadioButton();
            this.PnlCompleted = new System.Windows.Forms.Panel();
            this.BtnBack = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.label11 = new System.Windows.Forms.Label();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxQuestion)).BeginInit();
            this.groupBox2.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.GrpOption.SuspendLayout();
            this.PnlCompleted.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.Turquoise;
            this.groupBox1.Controls.Add(this.FlxQuestion);
            this.groupBox1.Controls.Add(this.label8);
            this.groupBox1.Controls.Add(this.label7);
            this.groupBox1.Controls.Add(this.TxtTotalMarks);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.TxtEmpName);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.TxtBatchNo);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.LblHlp);
            this.groupBox1.Controls.Add(this.TxtPrgmName);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.DTPEnt);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtAccyear);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.LblEntryNo);
            this.groupBox1.Controls.Add(this.TxtEmpCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(799, 152);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // FlxQuestion
            // 
            this.FlxQuestion.AutoResize = true;
            this.FlxQuestion.BackColor = System.Drawing.Color.Red;
            this.FlxQuestion.BackColorAlternate = System.Drawing.Color.Red;
            this.FlxQuestion.BackColorBkg = System.Drawing.Color.Turquoise;
            this.FlxQuestion.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.None;
            this.FlxQuestion.Cols = 1;
            this.FlxQuestion.ColumnInfo = "1,0,0,0,50,95,Columns:";
            this.FlxQuestion.ColWidthMax = 50;
            this.FlxQuestion.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.FlxQuestion.FixedCols = 0;
            this.FlxQuestion.FixedRows = 0;
            this.FlxQuestion.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.FlxQuestion.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlxQuestion.Location = new System.Drawing.Point(3, 130);
            this.FlxQuestion.Name = "FlxQuestion";
            this.FlxQuestion.NodeClosedPicture = null;
            this.FlxQuestion.NodeOpenPicture = null;
            this.FlxQuestion.OutlineCol = -1;
            this.FlxQuestion.Rows = 1;
            this.FlxQuestion.ScrollBars = System.Windows.Forms.ScrollBars.None;
            this.FlxQuestion.Size = new System.Drawing.Size(793, 19);
            this.FlxQuestion.StyleInfo = resources.GetString("FlxQuestion.StyleInfo");
            this.FlxQuestion.TabIndex = 19713;
            this.FlxQuestion.TreeColor = System.Drawing.Color.DarkGray;
            this.FlxQuestion.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxQuestion_MouseClick);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(314, 10);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(170, 20);
            this.label8.TabIndex = 26;
            this.label8.Text = "Question Evaluation";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label7.Location = new System.Drawing.Point(584, 101);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(77, 15);
            this.label7.TabIndex = 25;
            this.label7.Text = "Total Marks :";
            // 
            // TxtTotalMarks
            // 
            this.TxtTotalMarks.Location = new System.Drawing.Point(665, 99);
            this.TxtTotalMarks.Name = "TxtTotalMarks";
            this.TxtTotalMarks.Size = new System.Drawing.Size(111, 20);
            this.TxtTotalMarks.TabIndex = 24;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(369, 107);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(48, 13);
            this.label4.TabIndex = 22;
            this.label4.Text = "Press F1";
            // 
            // TxtEmpName
            // 
            this.TxtEmpName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpName.Location = new System.Drawing.Point(119, 102);
            this.TxtEmpName.Name = "TxtEmpName";
            this.TxtEmpName.Size = new System.Drawing.Size(244, 20);
            this.TxtEmpName.TabIndex = 21;
            this.TxtEmpName.DoubleClick += new System.EventHandler(this.TxtEmpName_DoubleClick);
            this.TxtEmpName.Enter += new System.EventHandler(this.TxtEmpName_Enter);
            this.TxtEmpName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmpName_KeyDown);
            this.TxtEmpName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmpName_KeyPress);
            this.TxtEmpName.Leave += new System.EventHandler(this.TxtEmpName_Leave);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label5.Location = new System.Drawing.Point(9, 104);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(105, 15);
            this.label5.TabIndex = 20;
            this.label5.Text = "Employee Name :";
            // 
            // TxtBatchNo
            // 
            this.TxtBatchNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtBatchNo.Enabled = false;
            this.TxtBatchNo.Location = new System.Drawing.Point(665, 70);
            this.TxtBatchNo.Name = "TxtBatchNo";
            this.TxtBatchNo.Size = new System.Drawing.Size(112, 20);
            this.TxtBatchNo.TabIndex = 19;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label3.Location = new System.Drawing.Point(598, 72);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(63, 15);
            this.label3.TabIndex = 18;
            this.label3.Text = "Batch No :";
            // 
            // LblHlp
            // 
            this.LblHlp.AutoSize = true;
            this.LblHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblHlp.Location = new System.Drawing.Point(369, 75);
            this.LblHlp.Name = "LblHlp";
            this.LblHlp.Size = new System.Drawing.Size(48, 13);
            this.LblHlp.TabIndex = 17;
            this.LblHlp.Text = "Press F1";
            // 
            // TxtPrgmName
            // 
            this.TxtPrgmName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPrgmName.Location = new System.Drawing.Point(119, 70);
            this.TxtPrgmName.Name = "TxtPrgmName";
            this.TxtPrgmName.Size = new System.Drawing.Size(244, 20);
            this.TxtPrgmName.TabIndex = 16;
            this.TxtPrgmName.DoubleClick += new System.EventHandler(this.TxtPrgmName_DoubleClick);
            this.TxtPrgmName.Enter += new System.EventHandler(this.TxtPrgmName_Enter);
            this.TxtPrgmName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPrgmName_KeyDown);
            this.TxtPrgmName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPrgmName_KeyPress);
            this.TxtPrgmName.Leave += new System.EventHandler(this.TxtPrgmName_Leave);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label2.Location = new System.Drawing.Point(16, 71);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(98, 15);
            this.label2.TabIndex = 15;
            this.label2.Text = "Program Name :";
            // 
            // DTPEnt
            // 
            this.DTPEnt.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTPEnt.Location = new System.Drawing.Point(665, 40);
            this.DTPEnt.Name = "DTPEnt";
            this.DTPEnt.Size = new System.Drawing.Size(103, 20);
            this.DTPEnt.TabIndex = 12;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label1.Location = new System.Drawing.Point(562, 41);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(99, 15);
            this.label1.TabIndex = 11;
            this.label1.Text = "Evaluation Date :";
            // 
            // TxtAccyear
            // 
            this.TxtAccyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccyear.Location = new System.Drawing.Point(260, 37);
            this.TxtAccyear.Name = "TxtAccyear";
            this.TxtAccyear.ReadOnly = true;
            this.TxtAccyear.Size = new System.Drawing.Size(103, 20);
            this.TxtAccyear.TabIndex = 10;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Enabled = false;
            this.TxtEntryNo.Location = new System.Drawing.Point(119, 37);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(142, 20);
            this.TxtEntryNo.TabIndex = 9;
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblEntryNo.Location = new System.Drawing.Point(25, 39);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(89, 15);
            this.LblEntryNo.TabIndex = 8;
            this.LblEntryNo.Text = "Evaluation No :";
            // 
            // TxtEmpCode
            // 
            this.TxtEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpCode.Location = new System.Drawing.Point(119, 102);
            this.TxtEmpCode.Name = "TxtEmpCode";
            this.TxtEmpCode.Size = new System.Drawing.Size(244, 20);
            this.TxtEmpCode.TabIndex = 23;
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.Turquoise;
            this.groupBox2.Controls.Add(this.groupBox3);
            this.groupBox2.Controls.Add(this.BtnPrevious);
            this.groupBox2.Controls.Add(this.lblTotQuestionMarks);
            this.groupBox2.Controls.Add(this.label10);
            this.groupBox2.Controls.Add(this.LblMark);
            this.groupBox2.Controls.Add(this.TxtMark);
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Controls.Add(this.TxtAnswers);
            this.groupBox2.Controls.Add(this.lblQuestionDescription);
            this.groupBox2.Controls.Add(this.GrpOption);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 152);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(799, 399);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.LblEvaluatedQuestion);
            this.groupBox3.Controls.Add(this.label6);
            this.groupBox3.Controls.Add(this.LblQuestionNo);
            this.groupBox3.Controls.Add(this.ChkCorrect);
            this.groupBox3.Controls.Add(this.ChkWrong);
            this.groupBox3.Controls.Add(this.LblOverAllMarks);
            this.groupBox3.Controls.Add(this.label12);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox3.Location = new System.Drawing.Point(3, 16);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(793, 59);
            this.groupBox3.TabIndex = 19713;
            this.groupBox3.TabStop = false;
            this.groupBox3.Enter += new System.EventHandler(this.groupBox3_Enter);
            // 
            // LblEvaluatedQuestion
            // 
            this.LblEvaluatedQuestion.AutoSize = true;
            this.LblEvaluatedQuestion.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEvaluatedQuestion.Location = new System.Drawing.Point(15, 12);
            this.LblEvaluatedQuestion.Name = "LblEvaluatedQuestion";
            this.LblEvaluatedQuestion.Size = new System.Drawing.Size(204, 16);
            this.LblEvaluatedQuestion.TabIndex = 19711;
            this.LblEvaluatedQuestion.Text = "Evaluated Questions 1. of 15";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(31, 35);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(135, 16);
            this.label6.TabIndex = 0;
            this.label6.Text = "Question Number :";
            // 
            // LblQuestionNo
            // 
            this.LblQuestionNo.AutoSize = true;
            this.LblQuestionNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold);
            this.LblQuestionNo.Location = new System.Drawing.Point(170, 34);
            this.LblQuestionNo.Name = "LblQuestionNo";
            this.LblQuestionNo.Size = new System.Drawing.Size(12, 16);
            this.LblQuestionNo.TabIndex = 1;
            this.LblQuestionNo.Text = ".";
            // 
            // ChkCorrect
            // 
            this.ChkCorrect.AutoSize = true;
            this.ChkCorrect.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.ChkCorrect.Location = new System.Drawing.Point(293, 31);
            this.ChkCorrect.Name = "ChkCorrect";
            this.ChkCorrect.Size = new System.Drawing.Size(65, 19);
            this.ChkCorrect.TabIndex = 23;
            this.ChkCorrect.Text = "Correct";
            this.ChkCorrect.UseVisualStyleBackColor = true;
            this.ChkCorrect.CheckedChanged += new System.EventHandler(this.ChkCorrect_CheckedChanged);
            // 
            // ChkWrong
            // 
            this.ChkWrong.AutoSize = true;
            this.ChkWrong.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.ChkWrong.Location = new System.Drawing.Point(410, 31);
            this.ChkWrong.Name = "ChkWrong";
            this.ChkWrong.Size = new System.Drawing.Size(62, 19);
            this.ChkWrong.TabIndex = 24;
            this.ChkWrong.Text = "Wrong";
            this.ChkWrong.UseVisualStyleBackColor = true;
            this.ChkWrong.CheckedChanged += new System.EventHandler(this.checkBox2_CheckedChanged);
            // 
            // LblOverAllMarks
            // 
            this.LblOverAllMarks.AutoSize = true;
            this.LblOverAllMarks.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblOverAllMarks.Location = new System.Drawing.Point(696, 11);
            this.LblOverAllMarks.Name = "LblOverAllMarks";
            this.LblOverAllMarks.Size = new System.Drawing.Size(11, 15);
            this.LblOverAllMarks.TabIndex = 31;
            this.LblOverAllMarks.Text = ".";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.Location = new System.Drawing.Point(589, 10);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(103, 15);
            this.label12.TabIndex = 30;
            this.label12.Text = "OverAll Marks :";
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.BackColor = System.Drawing.Color.White;
            this.BtnPrevious.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrevious.BackgroundImage")));
            this.BtnPrevious.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.ForeColor = System.Drawing.Color.White;
            this.BtnPrevious.Location = new System.Drawing.Point(389, 359);
            this.BtnPrevious.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(86, 30);
            this.BtnPrevious.TabIndex = 34;
            this.BtnPrevious.Text = "&Previous";
            this.BtnPrevious.UseVisualStyleBackColor = false;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // lblTotQuestionMarks
            // 
            this.lblTotQuestionMarks.AutoSize = true;
            this.lblTotQuestionMarks.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblTotQuestionMarks.Location = new System.Drawing.Point(699, 333);
            this.lblTotQuestionMarks.Name = "lblTotQuestionMarks";
            this.lblTotQuestionMarks.Size = new System.Drawing.Size(11, 13);
            this.lblTotQuestionMarks.TabIndex = 33;
            this.lblTotQuestionMarks.Text = ".";
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(679, 334);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(13, 13);
            this.label10.TabIndex = 32;
            this.label10.Text = "/";
            // 
            // LblMark
            // 
            this.LblMark.AutoSize = true;
            this.LblMark.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblMark.Location = new System.Drawing.Point(564, 331);
            this.LblMark.Name = "LblMark";
            this.LblMark.Size = new System.Drawing.Size(47, 15);
            this.LblMark.TabIndex = 27;
            this.LblMark.Text = "Marks :";
            this.LblMark.Visible = false;
            // 
            // TxtMark
            // 
            this.TxtMark.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMark.Location = new System.Drawing.Point(615, 330);
            this.TxtMark.Name = "TxtMark";
            this.TxtMark.Size = new System.Drawing.Size(60, 20);
            this.TxtMark.TabIndex = 26;
            this.TxtMark.Visible = false;
            this.TxtMark.Validating += new System.ComponentModel.CancelEventHandler(this.TxtMark_Validating);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(306, 359);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 22;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click_2);
            // 
            // TxtAnswers
            // 
            this.TxtAnswers.Location = new System.Drawing.Point(196, 146);
            this.TxtAnswers.Multiline = true;
            this.TxtAnswers.Name = "TxtAnswers";
            this.TxtAnswers.ReadOnly = true;
            this.TxtAnswers.Size = new System.Drawing.Size(597, 122);
            this.TxtAnswers.TabIndex = 3;
            this.TxtAnswers.Text = "    ";
            // 
            // lblQuestionDescription
            // 
            this.lblQuestionDescription.AutoEllipsis = true;
            this.lblQuestionDescription.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblQuestionDescription.Location = new System.Drawing.Point(192, 80);
            this.lblQuestionDescription.Name = "lblQuestionDescription";
            this.lblQuestionDescription.Size = new System.Drawing.Size(593, 57);
            this.lblQuestionDescription.TabIndex = 2;
            this.lblQuestionDescription.Text = ".";
            // 
            // GrpOption
            // 
            this.GrpOption.Controls.Add(this.OptionD);
            this.GrpOption.Controls.Add(this.OptionC);
            this.GrpOption.Controls.Add(this.OptionB);
            this.GrpOption.Controls.Add(this.OptionA);
            this.GrpOption.Location = new System.Drawing.Point(192, 146);
            this.GrpOption.Name = "GrpOption";
            this.GrpOption.Size = new System.Drawing.Size(596, 173);
            this.GrpOption.TabIndex = 19712;
            this.GrpOption.TabStop = false;
            this.GrpOption.Visible = false;
            // 
            // OptionD
            // 
            this.OptionD.AutoEllipsis = true;
            this.OptionD.Enabled = false;
            this.OptionD.Location = new System.Drawing.Point(53, 132);
            this.OptionD.Name = "OptionD";
            this.OptionD.Size = new System.Drawing.Size(543, 26);
            this.OptionD.TabIndex = 3;
            this.OptionD.TabStop = true;
            this.OptionD.Text = "radioButton4";
            this.OptionD.UseVisualStyleBackColor = true;
            // 
            // OptionC
            // 
            this.OptionC.AutoEllipsis = true;
            this.OptionC.Enabled = false;
            this.OptionC.Location = new System.Drawing.Point(53, 98);
            this.OptionC.Name = "OptionC";
            this.OptionC.Size = new System.Drawing.Size(538, 24);
            this.OptionC.TabIndex = 2;
            this.OptionC.TabStop = true;
            this.OptionC.Text = "radioButton3";
            this.OptionC.UseVisualStyleBackColor = true;
            // 
            // OptionB
            // 
            this.OptionB.AutoEllipsis = true;
            this.OptionB.Enabled = false;
            this.OptionB.Location = new System.Drawing.Point(53, 64);
            this.OptionB.Name = "OptionB";
            this.OptionB.Size = new System.Drawing.Size(535, 28);
            this.OptionB.TabIndex = 1;
            this.OptionB.TabStop = true;
            this.OptionB.Text = "radioButton2";
            this.OptionB.UseVisualStyleBackColor = true;
            // 
            // OptionA
            // 
            this.OptionA.AutoEllipsis = true;
            this.OptionA.Enabled = false;
            this.OptionA.Location = new System.Drawing.Point(53, 30);
            this.OptionA.Name = "OptionA";
            this.OptionA.Size = new System.Drawing.Size(537, 28);
            this.OptionA.TabIndex = 0;
            this.OptionA.TabStop = true;
            this.OptionA.Text = "radioButton1";
            this.OptionA.UseVisualStyleBackColor = true;
            // 
            // PnlCompleted
            // 
            this.PnlCompleted.BackColor = System.Drawing.Color.Turquoise;
            this.PnlCompleted.Controls.Add(this.BtnBack);
            this.PnlCompleted.Controls.Add(this.BtnCancel);
            this.PnlCompleted.Controls.Add(this.label11);
            this.PnlCompleted.Dock = System.Windows.Forms.DockStyle.Fill;
            this.PnlCompleted.Location = new System.Drawing.Point(0, 152);
            this.PnlCompleted.Name = "PnlCompleted";
            this.PnlCompleted.Size = new System.Drawing.Size(799, 399);
            this.PnlCompleted.TabIndex = 19711;
            this.PnlCompleted.Visible = false;
            // 
            // BtnBack
            // 
            this.BtnBack.BackColor = System.Drawing.Color.White;
            this.BtnBack.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnBack.BackgroundImage")));
            this.BtnBack.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnBack.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnBack.ForeColor = System.Drawing.Color.White;
            this.BtnBack.Location = new System.Drawing.Point(320, 221);
            this.BtnBack.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnBack.Name = "BtnBack";
            this.BtnBack.Size = new System.Drawing.Size(75, 30);
            this.BtnBack.TabIndex = 31;
            this.BtnBack.Text = "&Back";
            this.BtnBack.UseVisualStyleBackColor = false;
            this.BtnBack.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(403, 221);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 32;
            this.BtnCancel.Text = "&Exit";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 18F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.Location = new System.Drawing.Point(184, 85);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(0, 29);
            this.label11.TabIndex = 0;
            // 
            // FrmQuestionEvaluation
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(799, 551);
            this.Controls.Add(this.PnlCompleted);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmQuestionEvaluation";
            this.Tag = "Question Evaluation";
            this.Load += new System.EventHandler(this.FrmQuestionEvaluation_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxQuestion)).EndInit();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.GrpOption.ResumeLayout(false);
            this.PnlCompleted.ResumeLayout(false);
            this.PnlCompleted.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.TextBox TxtAccyear;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.DateTimePicker DTPEnt;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblHlp;
        private System.Windows.Forms.TextBox TxtPrgmName;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtBatchNo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtEmpName;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtEmpCode;
        private System.Windows.Forms.Label LblQuestionNo;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtAnswers;
        private System.Windows.Forms.Label lblQuestionDescription;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.TextBox TxtTotalMarks;
        private System.Windows.Forms.CheckBox ChkWrong;
        private System.Windows.Forms.CheckBox ChkCorrect;
        private System.Windows.Forms.Label LblMark;
        private System.Windows.Forms.TextBox TxtMark;
        private System.Windows.Forms.Label LblOverAllMarks;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Label lblTotQuestionMarks;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Panel PnlCompleted;
        private System.Windows.Forms.Button BtnBack;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.GroupBox GrpOption;
        private System.Windows.Forms.RadioButton OptionD;
        private System.Windows.Forms.RadioButton OptionC;
        private System.Windows.Forms.RadioButton OptionB;
        private System.Windows.Forms.RadioButton OptionA;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label LblEvaluatedQuestion;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxQuestion;
        private System.Windows.Forms.GroupBox groupBox3;
    }
}