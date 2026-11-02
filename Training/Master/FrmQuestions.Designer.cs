namespace SWOT_MFG
{
    partial class FrmQuestions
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
            this.components = new System.ComponentModel.Container();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmQuestions));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.FlxQuestion = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.label4 = new System.Windows.Forms.Label();
            this.LblEmployee = new System.Windows.Forms.TextBox();
            this.LblPgm = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label40 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.PnlCompleted = new System.Windows.Forms.Panel();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtTheory = new System.Windows.Forms.TextBox();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.OptionD = new System.Windows.Forms.RadioButton();
            this.OptionC = new System.Windows.Forms.RadioButton();
            this.OptionB = new System.Windows.Forms.RadioButton();
            this.OptionA = new System.Windows.Forms.RadioButton();
            this.panel1 = new System.Windows.Forms.Panel();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.LblQuestion = new System.Windows.Forms.Label();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.label2 = new System.Windows.Forms.Label();
            this.LblQno = new System.Windows.Forms.Label();
            this.LblTime = new System.Windows.Forms.Label();
            this.lblQN = new System.Windows.Forms.Label();
            this.timer1 = new System.Windows.Forms.Timer(this.components);
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxQuestion)).BeginInit();
            this.groupBox2.SuspendLayout();
            this.PnlCompleted.SuspendLayout();
            this.panel1.SuspendLayout();
            this.groupBox4.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.Turquoise;
            this.groupBox1.Controls.Add(this.FlxQuestion);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.LblEmployee);
            this.groupBox1.Controls.Add(this.LblPgm);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.label40);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(732, 112);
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
            this.FlxQuestion.Location = new System.Drawing.Point(3, 90);
            this.FlxQuestion.Name = "FlxQuestion";
            this.FlxQuestion.NodeClosedPicture = null;
            this.FlxQuestion.NodeOpenPicture = null;
            this.FlxQuestion.OutlineCol = -1;
            this.FlxQuestion.Rows = 1;
            this.FlxQuestion.ScrollBars = System.Windows.Forms.ScrollBars.None;
            this.FlxQuestion.Size = new System.Drawing.Size(726, 19);
            this.FlxQuestion.StyleInfo = resources.GetString("FlxQuestion.StyleInfo");
            this.FlxQuestion.TabIndex = 19712;
            this.FlxQuestion.TreeColor = System.Drawing.Color.DarkGray;
            this.FlxQuestion.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxQuestion_MouseClick_1);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(303, 13);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(122, 16);
            this.label4.TabIndex = 19710;
            this.label4.Text = "Question 1. of 15";
            // 
            // LblEmployee
            // 
            this.LblEmployee.Location = new System.Drawing.Point(520, 44);
            this.LblEmployee.Name = "LblEmployee";
            this.LblEmployee.ReadOnly = true;
            this.LblEmployee.Size = new System.Drawing.Size(202, 20);
            this.LblEmployee.TabIndex = 19709;
            // 
            // LblPgm
            // 
            this.LblPgm.Location = new System.Drawing.Point(107, 44);
            this.LblPgm.Name = "LblPgm";
            this.LblPgm.ReadOnly = true;
            this.LblPgm.Size = new System.Drawing.Size(290, 20);
            this.LblPgm.TabIndex = 19708;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(414, 45);
            this.label1.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(105, 15);
            this.label1.TabIndex = 19706;
            this.label1.Text = "Employee Name :";
            // 
            // label40
            // 
            this.label40.AutoSize = true;
            this.label40.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label40.ForeColor = System.Drawing.Color.Black;
            this.label40.Location = new System.Drawing.Point(7, 46);
            this.label40.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label40.Name = "label40";
            this.label40.Size = new System.Drawing.Size(98, 15);
            this.label40.TabIndex = 19704;
            this.label40.Text = "Program Name :";
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.Turquoise;
            this.groupBox2.Controls.Add(this.PnlCompleted);
            this.groupBox2.Controls.Add(this.TxtTheory);
            this.groupBox2.Controls.Add(this.BtnPrevious);
            this.groupBox2.Controls.Add(this.BtnNext);
            this.groupBox2.Controls.Add(this.OptionD);
            this.groupBox2.Controls.Add(this.OptionC);
            this.groupBox2.Controls.Add(this.OptionB);
            this.groupBox2.Controls.Add(this.OptionA);
            this.groupBox2.Controls.Add(this.panel1);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 112);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(732, 358);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // PnlCompleted
            // 
            this.PnlCompleted.Controls.Add(this.BtnSubmit);
            this.PnlCompleted.Controls.Add(this.BtnCancel);
            this.PnlCompleted.Controls.Add(this.label3);
            this.PnlCompleted.Dock = System.Windows.Forms.DockStyle.Fill;
            this.PnlCompleted.Location = new System.Drawing.Point(3, 16);
            this.PnlCompleted.Name = "PnlCompleted";
            this.PnlCompleted.Size = new System.Drawing.Size(726, 339);
            this.PnlCompleted.TabIndex = 19710;
            this.PnlCompleted.Visible = false;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(285, 221);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 31;
            this.BtnSubmit.Text = "&Back";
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
            this.BtnCancel.Location = new System.Drawing.Point(368, 221);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 32;
            this.BtnCancel.Text = "&Exit";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click_1);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 18F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(182, 85);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(364, 29);
            this.label3.TabIndex = 0;
            this.label3.Text = "Exam Completed Successfully";
            // 
            // TxtTheory
            // 
            this.TxtTheory.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTheory.Location = new System.Drawing.Point(5, 145);
            this.TxtTheory.Multiline = true;
            this.TxtTheory.Name = "TxtTheory";
            this.TxtTheory.Size = new System.Drawing.Size(721, 182);
            this.TxtTheory.TabIndex = 19711;
            this.TxtTheory.Visible = false;
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.BackColor = System.Drawing.Color.White;
            this.BtnPrevious.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrevious.BackgroundImage")));
            this.BtnPrevious.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.ForeColor = System.Drawing.Color.White;
            this.BtnPrevious.Location = new System.Drawing.Point(368, 333);
            this.BtnPrevious.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(75, 30);
            this.BtnPrevious.TabIndex = 18;
            this.BtnPrevious.Text = "&Previous";
            this.BtnPrevious.UseVisualStyleBackColor = false;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // BtnNext
            // 
            this.BtnNext.BackColor = System.Drawing.Color.White;
            this.BtnNext.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnNext.BackgroundImage")));
            this.BtnNext.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.ForeColor = System.Drawing.Color.White;
            this.BtnNext.Location = new System.Drawing.Point(285, 333);
            this.BtnNext.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(75, 30);
            this.BtnNext.TabIndex = 17;
            this.BtnNext.Text = "&Submit";
            this.BtnNext.UseVisualStyleBackColor = false;
            this.BtnNext.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // OptionD
            // 
            this.OptionD.AutoEllipsis = true;
            this.OptionD.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.OptionD.Location = new System.Drawing.Point(170, 267);
            this.OptionD.Name = "OptionD";
            this.OptionD.Size = new System.Drawing.Size(559, 37);
            this.OptionD.TabIndex = 4;
            this.OptionD.TabStop = true;
            this.OptionD.Text = "radioButton4";
            this.OptionD.UseVisualStyleBackColor = true;
            this.OptionD.Visible = false;
            // 
            // OptionC
            // 
            this.OptionC.AutoEllipsis = true;
            this.OptionC.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.OptionC.Location = new System.Drawing.Point(170, 230);
            this.OptionC.Name = "OptionC";
            this.OptionC.Size = new System.Drawing.Size(552, 31);
            this.OptionC.TabIndex = 3;
            this.OptionC.TabStop = true;
            this.OptionC.Text = "radioButton3";
            this.OptionC.UseVisualStyleBackColor = true;
            this.OptionC.Visible = false;
            // 
            // OptionB
            // 
            this.OptionB.AutoEllipsis = true;
            this.OptionB.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.OptionB.Location = new System.Drawing.Point(170, 187);
            this.OptionB.Name = "OptionB";
            this.OptionB.Size = new System.Drawing.Size(556, 37);
            this.OptionB.TabIndex = 2;
            this.OptionB.TabStop = true;
            this.OptionB.Text = "radioButton2";
            this.OptionB.UseVisualStyleBackColor = true;
            this.OptionB.Visible = false;
            // 
            // OptionA
            // 
            this.OptionA.AutoEllipsis = true;
            this.OptionA.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.OptionA.Location = new System.Drawing.Point(170, 158);
            this.OptionA.Name = "OptionA";
            this.OptionA.Size = new System.Drawing.Size(556, 23);
            this.OptionA.TabIndex = 1;
            this.OptionA.TabStop = true;
            this.OptionA.Text = "radioButton1";
            this.OptionA.UseVisualStyleBackColor = true;
            this.OptionA.Visible = false;
            // 
            // panel1
            // 
            this.panel1.Controls.Add(this.groupBox4);
            this.panel1.Controls.Add(this.groupBox3);
            this.panel1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.panel1.Location = new System.Drawing.Point(3, 16);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(726, 339);
            this.panel1.TabIndex = 0;
            // 
            // groupBox4
            // 
            this.groupBox4.Controls.Add(this.LblQuestion);
            this.groupBox4.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox4.Location = new System.Drawing.Point(0, 49);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(726, 290);
            this.groupBox4.TabIndex = 19712;
            this.groupBox4.TabStop = false;
            // 
            // LblQuestion
            // 
            this.LblQuestion.AutoEllipsis = true;
            this.LblQuestion.Dock = System.Windows.Forms.DockStyle.Fill;
            this.LblQuestion.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblQuestion.Location = new System.Drawing.Point(3, 16);
            this.LblQuestion.Name = "LblQuestion";
            this.LblQuestion.Size = new System.Drawing.Size(720, 271);
            this.LblQuestion.TabIndex = 19709;
            this.LblQuestion.Text = "LblQuestion";
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.label2);
            this.groupBox3.Controls.Add(this.LblQno);
            this.groupBox3.Controls.Add(this.LblTime);
            this.groupBox3.Controls.Add(this.lblQN);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox3.Location = new System.Drawing.Point(0, 0);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(726, 49);
            this.groupBox3.TabIndex = 19711;
            this.groupBox3.TabStop = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(8, 12);
            this.label2.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(135, 16);
            this.label2.TabIndex = 19708;
            this.label2.Text = "Question Number :";
            // 
            // LblQno
            // 
            this.LblQno.AutoSize = true;
            this.LblQno.Location = new System.Drawing.Point(46, 33);
            this.LblQno.Name = "LblQno";
            this.LblQno.Size = new System.Drawing.Size(35, 13);
            this.LblQno.TabIndex = 19710;
            this.LblQno.Text = "label5";
            this.LblQno.Visible = false;
            // 
            // LblTime
            // 
            this.LblTime.AutoSize = true;
            this.LblTime.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTime.Location = new System.Drawing.Point(612, 13);
            this.LblTime.Name = "LblTime";
            this.LblTime.Size = new System.Drawing.Size(57, 20);
            this.LblTime.TabIndex = 5;
            this.LblTime.Text = "label5";
            // 
            // lblQN
            // 
            this.lblQN.AutoSize = true;
            this.lblQN.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblQN.Location = new System.Drawing.Point(145, 13);
            this.lblQN.Name = "lblQN";
            this.lblQN.Size = new System.Drawing.Size(51, 16);
            this.lblQN.TabIndex = 19708;
            this.lblQN.Text = "label1";
            // 
            // timer1
            // 
            this.timer1.Enabled = true;
            this.timer1.Interval = 1000;
            this.timer1.Tick += new System.EventHandler(this.timer1_Tick);
            // 
            // FrmQuestions
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(732, 470);
            this.ControlBox = false;
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmQuestions";
            this.Text = "Questions";
            this.Load += new System.EventHandler(this.FrmQuestions_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxQuestion)).EndInit();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.PnlCompleted.ResumeLayout(false);
            this.PnlCompleted.PerformLayout();
            this.panel1.ResumeLayout(false);
            this.groupBox4.ResumeLayout(false);
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label40;
        private System.Windows.Forms.RadioButton OptionD;
        private System.Windows.Forms.RadioButton OptionC;
        private System.Windows.Forms.RadioButton OptionB;
        private System.Windows.Forms.RadioButton OptionA;
        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.Label LblQuestion;
        private System.Windows.Forms.Label lblQN;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Timer timer1;
        private System.Windows.Forms.Label LblTime;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Panel PnlCompleted;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox LblEmployee;
        private System.Windows.Forms.TextBox LblPgm;
        private System.Windows.Forms.Label LblQno;
        private System.Windows.Forms.TextBox TxtTheory;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxQuestion;
        private System.Windows.Forms.GroupBox groupBox4;
        private System.Windows.Forms.GroupBox groupBox3;
    }
}