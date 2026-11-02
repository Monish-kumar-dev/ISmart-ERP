namespace SWOT_MFG
{
    partial class FrmLoanRequest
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLoanRequest));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TpLoanRequest = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.s = new System.Windows.Forms.Label();
            this.TxtRemarks = new System.Windows.Forms.TextBox();
            this.Remarks = new System.Windows.Forms.Label();
            this.ChkEliglible = new System.Windows.Forms.CheckBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtLoanEligibleAmt = new System.Windows.Forms.TextBox();
            this.DtpEff = new System.Windows.Forms.DateTimePicker();
            this.TxtEffectiveDate = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.numericUpDownYY = new System.Windows.Forms.NumericUpDown();
            this.numericUpDownMM = new System.Windows.Forms.NumericUpDown();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblS4 = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.richTxtDescription = new System.Windows.Forms.RichTextBox();
            this.TxtSubject = new System.Windows.Forms.TextBox();
            this.TxtLoanAmount = new System.Windows.Forms.TextBox();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.LblLoanRequestNo = new System.Windows.Forms.Label();
            this.LblSubject = new System.Windows.Forms.Label();
            this.LblEmployeeName = new System.Windows.Forms.Label();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.LblEmployeeCode = new System.Windows.Forms.Label();
            this.LblBalanceLeave = new System.Windows.Forms.Label();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.LblLoanAmount = new System.Windows.Forms.Label();
            this.LblLoanRequestDate = new System.Windows.Forms.Label();
            this.TxtLoanRequestNo = new System.Windows.Forms.TextBox();
            this.TxtLoanRequestDate = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.FlxSLoanRequest = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GrdLoanRequest1 = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewTextBoxColumn9 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn10 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblSLoanRequestNo = new System.Windows.Forms.Label();
            this.TxtSLoanRequestNo = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LoanRequestNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LoanRequestDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TpLoanRequest.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.numericUpDownYY)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.numericUpDownMM)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSLoanRequest)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLoanRequest1)).BeginInit();
            this.SuspendLayout();
            // 
            // TpLoanRequest
            // 
            this.TpLoanRequest.Controls.Add(this.Add);
            this.TpLoanRequest.Controls.Add(this.Edit);
            this.TpLoanRequest.Location = new System.Drawing.Point(-1, -1);
            this.TpLoanRequest.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TpLoanRequest.Name = "TpLoanRequest";
            this.TpLoanRequest.SelectedIndex = 0;
            this.TpLoanRequest.Size = new System.Drawing.Size(732, 530);
            this.TpLoanRequest.TabIndex = 25;
            this.TpLoanRequest.SelectedIndexChanged += new System.EventHandler(this.TpLoanRequest_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.s);
            this.Add.Controls.Add(this.TxtRemarks);
            this.Add.Controls.Add(this.Remarks);
            this.Add.Controls.Add(this.ChkEliglible);
            this.Add.Controls.Add(this.label6);
            this.Add.Controls.Add(this.TxtLoanEligibleAmt);
            this.Add.Controls.Add(this.DtpEff);
            this.Add.Controls.Add(this.TxtEffectiveDate);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.numericUpDownYY);
            this.Add.Controls.Add(this.numericUpDownMM);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.LblS4);
            this.Add.Controls.Add(this.LblS3);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.richTxtDescription);
            this.Add.Controls.Add(this.TxtSubject);
            this.Add.Controls.Add(this.TxtLoanAmount);
            this.Add.Controls.Add(this.TxtAccountYear);
            this.Add.Controls.Add(this.LblLoanRequestNo);
            this.Add.Controls.Add(this.LblSubject);
            this.Add.Controls.Add(this.LblEmployeeName);
            this.Add.Controls.Add(this.TxtEmployeeName);
            this.Add.Controls.Add(this.LblEmployeeCode);
            this.Add.Controls.Add(this.LblBalanceLeave);
            this.Add.Controls.Add(this.TxtEmployeeCode);
            this.Add.Controls.Add(this.LblLoanAmount);
            this.Add.Controls.Add(this.LblLoanRequestDate);
            this.Add.Controls.Add(this.TxtLoanRequestNo);
            this.Add.Controls.Add(this.TxtLoanRequestDate);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(724, 502);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // s
            // 
            this.s.AutoSize = true;
            this.s.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.s.ForeColor = System.Drawing.Color.Blue;
            this.s.Location = new System.Drawing.Point(690, 100);
            this.s.Name = "s";
            this.s.Size = new System.Drawing.Size(12, 15);
            this.s.TabIndex = 57;
            this.s.Text = "*";
            this.s.Visible = false;
            // 
            // TxtRemarks
            // 
            this.TxtRemarks.BackColor = System.Drawing.SystemColors.Window;
            this.TxtRemarks.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRemarks.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRemarks.Location = new System.Drawing.Point(386, 98);
            this.TxtRemarks.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtRemarks.MaxLength = 100;
            this.TxtRemarks.Multiline = true;
            this.TxtRemarks.Name = "TxtRemarks";
            this.TxtRemarks.Size = new System.Drawing.Size(298, 40);
            this.TxtRemarks.TabIndex = 56;
            this.TxtRemarks.Tag = "";
            this.TxtRemarks.Visible = false;
            // 
            // Remarks
            // 
            this.Remarks.AutoSize = true;
            this.Remarks.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Remarks.ForeColor = System.Drawing.SystemColors.ControlText;
            this.Remarks.Location = new System.Drawing.Point(318, 96);
            this.Remarks.Name = "Remarks";
            this.Remarks.Size = new System.Drawing.Size(63, 15);
            this.Remarks.TabIndex = 55;
            this.Remarks.Text = "Remarks :";
            this.Remarks.Visible = false;
            // 
            // ChkEliglible
            // 
            this.ChkEliglible.AutoSize = true;
            this.ChkEliglible.Location = new System.Drawing.Point(293, 74);
            this.ChkEliglible.Name = "ChkEliglible";
            this.ChkEliglible.Size = new System.Drawing.Size(114, 19);
            this.ChkEliglible.TabIndex = 54;
            this.ChkEliglible.Text = "Special Eliglible";
            this.ChkEliglible.UseVisualStyleBackColor = true;
            this.ChkEliglible.CheckedChanged += new System.EventHandler(this.ChkEliglible_CheckedChanged);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(5, 74);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(133, 15);
            this.label6.TabIndex = 53;
            this.label6.Text = "Loan Eliglible Amount :";
            // 
            // TxtLoanEligibleAmt
            // 
            this.TxtLoanEligibleAmt.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLoanEligibleAmt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLoanEligibleAmt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLoanEligibleAmt.Location = new System.Drawing.Point(142, 72);
            this.TxtLoanEligibleAmt.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtLoanEligibleAmt.MaxLength = 100;
            this.TxtLoanEligibleAmt.Name = "TxtLoanEligibleAmt";
            this.TxtLoanEligibleAmt.ReadOnly = true;
            this.TxtLoanEligibleAmt.Size = new System.Drawing.Size(130, 21);
            this.TxtLoanEligibleAmt.TabIndex = 52;
            this.TxtLoanEligibleAmt.Tag = "";
            this.TxtLoanEligibleAmt.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // DtpEff
            // 
            this.DtpEff.Location = new System.Drawing.Point(255, 142);
            this.DtpEff.Name = "DtpEff";
            this.DtpEff.Size = new System.Drawing.Size(19, 21);
            this.DtpEff.TabIndex = 51;
            this.DtpEff.ValueChanged += new System.EventHandler(this.DtpEff_ValueChanged);
            this.DtpEff.Validated += new System.EventHandler(this.DtpEff_Validated);
            // 
            // TxtEffectiveDate
            // 
            this.TxtEffectiveDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEffectiveDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEffectiveDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEffectiveDate.Location = new System.Drawing.Point(143, 142);
            this.TxtEffectiveDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEffectiveDate.MaxLength = 100;
            this.TxtEffectiveDate.Name = "TxtEffectiveDate";
            this.TxtEffectiveDate.Size = new System.Drawing.Size(130, 21);
            this.TxtEffectiveDate.TabIndex = 50;
            this.TxtEffectiveDate.Tag = "";
            this.TxtEffectiveDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEffectiveDate_KeyPress);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label5.Location = new System.Drawing.Point(53, 145);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(87, 15);
            this.label5.TabIndex = 49;
            this.label5.Text = "Effective Date :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(709, 45);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 48;
            this.label4.Text = "*";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(275, 44);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 47;
            this.label3.Text = "*";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(189, 96);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(21, 15);
            this.label2.TabIndex = 46;
            this.label2.Text = "YY";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(145, 96);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(29, 15);
            this.label1.TabIndex = 45;
            this.label1.Text = "MM";
            // 
            // numericUpDownYY
            // 
            this.numericUpDownYY.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.numericUpDownYY.Location = new System.Drawing.Point(182, 113);
            this.numericUpDownYY.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.numericUpDownYY.Maximum = new decimal(new int[] {
            50,
            0,
            0,
            0});
            this.numericUpDownYY.Name = "numericUpDownYY";
            this.numericUpDownYY.Size = new System.Drawing.Size(32, 21);
            this.numericUpDownYY.TabIndex = 44;
            // 
            // numericUpDownMM
            // 
            this.numericUpDownMM.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.numericUpDownMM.Location = new System.Drawing.Point(141, 113);
            this.numericUpDownMM.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.numericUpDownMM.Maximum = new decimal(new int[] {
            11,
            0,
            0,
            0});
            this.numericUpDownMM.Name = "numericUpDownMM";
            this.numericUpDownMM.Size = new System.Drawing.Size(32, 21);
            this.numericUpDownMM.TabIndex = 43;
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(553, 461);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 42;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(680, 257);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(12, 15);
            this.LblS4.TabIndex = 40;
            this.LblS4.Text = "*";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(678, 185);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(12, 15);
            this.LblS3.TabIndex = 39;
            this.LblS3.Text = "*";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(218, 116);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 38;
            this.LblS2.Text = "*";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(668, 70);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 37;
            this.LblS1.Text = "*";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(264, 442);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 31;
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
            this.BtnCancel.Location = new System.Drawing.Point(351, 442);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 32;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // richTxtDescription
            // 
            this.richTxtDescription.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.richTxtDescription.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.richTxtDescription.Location = new System.Drawing.Point(142, 255);
            this.richTxtDescription.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.richTxtDescription.Name = "richTxtDescription";
            this.richTxtDescription.Size = new System.Drawing.Size(532, 183);
            this.richTxtDescription.TabIndex = 30;
            this.richTxtDescription.Tag = "S Description";
            this.richTxtDescription.Text = "";
            this.richTxtDescription.KeyDown += new System.Windows.Forms.KeyEventHandler(this.richTxtDescription_KeyDown);
            // 
            // TxtSubject
            // 
            this.TxtSubject.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSubject.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubject.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubject.Location = new System.Drawing.Point(142, 172);
            this.TxtSubject.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSubject.MaxLength = 200;
            this.TxtSubject.Multiline = true;
            this.TxtSubject.Name = "TxtSubject";
            this.TxtSubject.Size = new System.Drawing.Size(532, 72);
            this.TxtSubject.TabIndex = 28;
            this.TxtSubject.Tag = "S Subject";
            this.TxtSubject.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSubject_KeyDown);
            // 
            // TxtLoanAmount
            // 
            this.TxtLoanAmount.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLoanAmount.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLoanAmount.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLoanAmount.Location = new System.Drawing.Point(532, 72);
            this.TxtLoanAmount.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtLoanAmount.MaxLength = 100;
            this.TxtLoanAmount.Name = "TxtLoanAmount";
            this.TxtLoanAmount.Size = new System.Drawing.Size(130, 21);
            this.TxtLoanAmount.TabIndex = 25;
            this.TxtLoanAmount.Tag = "N Loan Aomunt";
            this.TxtLoanAmount.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtLoanAmount.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLoanAmount_KeyPress);
            this.TxtLoanAmount.Validated += new System.EventHandler(this.TxtLoanAmount_Validated);
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(207, 13);
            this.TxtAccountYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(65, 21);
            this.TxtAccountYear.TabIndex = 24;
            this.TxtAccountYear.Tag = "";
            // 
            // LblLoanRequestNo
            // 
            this.LblLoanRequestNo.AutoSize = true;
            this.LblLoanRequestNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoanRequestNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblLoanRequestNo.Location = new System.Drawing.Point(31, 16);
            this.LblLoanRequestNo.Name = "LblLoanRequestNo";
            this.LblLoanRequestNo.Size = new System.Drawing.Size(109, 15);
            this.LblLoanRequestNo.TabIndex = 17;
            this.LblLoanRequestNo.Text = "Loan Request No :";
            // 
            // LblSubject
            // 
            this.LblSubject.AutoSize = true;
            this.LblSubject.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSubject.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSubject.Location = new System.Drawing.Point(82, 174);
            this.LblSubject.Name = "LblSubject";
            this.LblSubject.Size = new System.Drawing.Size(54, 15);
            this.LblSubject.TabIndex = 23;
            this.LblSubject.Text = "Subject :";
            // 
            // LblEmployeeName
            // 
            this.LblEmployeeName.AutoSize = true;
            this.LblEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeName.Location = new System.Drawing.Point(424, 45);
            this.LblEmployeeName.Name = "LblEmployeeName";
            this.LblEmployeeName.Size = new System.Drawing.Size(105, 15);
            this.LblEmployeeName.TabIndex = 14;
            this.LblEmployeeName.Text = "Employee Name :";
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(531, 42);
            this.TxtEmployeeName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmployeeName.MaxLength = 100;
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.ReadOnly = true;
            this.TxtEmployeeName.Size = new System.Drawing.Size(175, 21);
            this.TxtEmployeeName.TabIndex = 12;
            this.TxtEmployeeName.Tag = "S Employee Name";
            // 
            // LblEmployeeCode
            // 
            this.LblEmployeeCode.AutoSize = true;
            this.LblEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblEmployeeCode.Location = new System.Drawing.Point(38, 45);
            this.LblEmployeeCode.Name = "LblEmployeeCode";
            this.LblEmployeeCode.Size = new System.Drawing.Size(100, 15);
            this.LblEmployeeCode.TabIndex = 13;
            this.LblEmployeeCode.Text = "Employee Code :";
            // 
            // LblBalanceLeave
            // 
            this.LblBalanceLeave.AutoSize = true;
            this.LblBalanceLeave.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblBalanceLeave.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblBalanceLeave.Location = new System.Drawing.Point(56, 114);
            this.LblBalanceLeave.Name = "LblBalanceLeave";
            this.LblBalanceLeave.Size = new System.Drawing.Size(80, 15);
            this.LblBalanceLeave.TabIndex = 20;
            this.LblBalanceLeave.Text = "Loan Period :";
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(142, 42);
            this.TxtEmployeeCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmployeeCode.MaxLength = 50;
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.ReadOnly = true;
            this.TxtEmployeeCode.Size = new System.Drawing.Size(130, 21);
            this.TxtEmployeeCode.TabIndex = 11;
            this.TxtEmployeeCode.Tag = "S Employee Code";
            this.TxtEmployeeCode.TextChanged += new System.EventHandler(this.TxtEmployeeCode_TextChanged);
            this.TxtEmployeeCode.DoubleClick += new System.EventHandler(this.TxtEmployeeCode_DoubleClick);
            this.TxtEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeCode_KeyDown);
            this.TxtEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeCode_KeyPress);
            // 
            // LblLoanAmount
            // 
            this.LblLoanAmount.AutoSize = true;
            this.LblLoanAmount.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoanAmount.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblLoanAmount.Location = new System.Drawing.Point(441, 72);
            this.LblLoanAmount.Name = "LblLoanAmount";
            this.LblLoanAmount.Size = new System.Drawing.Size(86, 15);
            this.LblLoanAmount.TabIndex = 19;
            this.LblLoanAmount.Text = "Loan Amount :";
            // 
            // LblLoanRequestDate
            // 
            this.LblLoanRequestDate.AutoSize = true;
            this.LblLoanRequestDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoanRequestDate.Location = new System.Drawing.Point(410, 16);
            this.LblLoanRequestDate.Name = "LblLoanRequestDate";
            this.LblLoanRequestDate.Size = new System.Drawing.Size(119, 15);
            this.LblLoanRequestDate.TabIndex = 18;
            this.LblLoanRequestDate.Text = "Loan Request Date :";
            // 
            // TxtLoanRequestNo
            // 
            this.TxtLoanRequestNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLoanRequestNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLoanRequestNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLoanRequestNo.Location = new System.Drawing.Point(142, 13);
            this.TxtLoanRequestNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtLoanRequestNo.MaxLength = 50;
            this.TxtLoanRequestNo.Name = "TxtLoanRequestNo";
            this.TxtLoanRequestNo.ReadOnly = true;
            this.TxtLoanRequestNo.Size = new System.Drawing.Size(66, 21);
            this.TxtLoanRequestNo.TabIndex = 15;
            this.TxtLoanRequestNo.Tag = "S Loan Request No";
            // 
            // TxtLoanRequestDate
            // 
            this.TxtLoanRequestDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLoanRequestDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLoanRequestDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLoanRequestDate.Location = new System.Drawing.Point(531, 13);
            this.TxtLoanRequestDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtLoanRequestDate.MaxLength = 100;
            this.TxtLoanRequestDate.Name = "TxtLoanRequestDate";
            this.TxtLoanRequestDate.ReadOnly = true;
            this.TxtLoanRequestDate.Size = new System.Drawing.Size(88, 21);
            this.TxtLoanRequestDate.TabIndex = 16;
            this.TxtLoanRequestDate.Tag = "D Loan Request Date";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.FlxSLoanRequest);
            this.Edit.Controls.Add(this.GrdLoanRequest1);
            this.Edit.Controls.Add(this.LblSDate);
            this.Edit.Controls.Add(this.DTP2);
            this.Edit.Controls.Add(this.DTP1);
            this.Edit.Controls.Add(this.TxtTo);
            this.Edit.Controls.Add(this.TxtFrom);
            this.Edit.Controls.Add(this.LblTo);
            this.Edit.Controls.Add(this.LblFrom);
            this.Edit.Controls.Add(this.LblHelp);
            this.Edit.Controls.Add(this.LblSLoanRequestNo);
            this.Edit.Controls.Add(this.TxtSLoanRequestNo);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(724, 502);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // FlxSLoanRequest
            // 
            this.FlxSLoanRequest.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlxSLoanRequest.AllowEditing = false;
            this.FlxSLoanRequest.AllowFiltering = true;
            this.FlxSLoanRequest.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlxSLoanRequest.ColumnInfo = resources.GetString("FlxSLoanRequest.ColumnInfo");
            this.FlxSLoanRequest.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxSLoanRequest.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxSLoanRequest.IgnoreDiacritics = true;
            this.FlxSLoanRequest.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlxSLoanRequest.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSLoanRequest.Location = new System.Drawing.Point(12, 75);
            this.FlxSLoanRequest.Name = "FlxSLoanRequest";
            this.FlxSLoanRequest.Rows.Count = 2;
            this.FlxSLoanRequest.Rows.DefaultSize = 20;
            this.FlxSLoanRequest.Size = new System.Drawing.Size(670, 420);
            this.FlxSLoanRequest.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxSLoanRequest.TabIndex = 93;
            this.FlxSLoanRequest.Tag = "";
            this.FlxSLoanRequest.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxSLoanRequest_MouseClick);
            // 
            // GrdLoanRequest1
            // 
            this.GrdLoanRequest1.BackgroundColor = System.Drawing.Color.White;
            this.GrdLoanRequest1.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdLoanRequest1.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdLoanRequest1.ColumnHeadersHeight = 40;
            this.GrdLoanRequest1.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdLoanRequest1.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn9,
            this.dataGridViewTextBoxColumn10,
            this.Column1,
            this.Column2,
            this.Column3});
            this.GrdLoanRequest1.GridColor = System.Drawing.Color.Black;
            this.GrdLoanRequest1.Location = new System.Drawing.Point(12, 121);
            this.GrdLoanRequest1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdLoanRequest1.Name = "GrdLoanRequest1";
            this.GrdLoanRequest1.RowHeadersWidth = 70;
            this.GrdLoanRequest1.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdLoanRequest1.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdLoanRequest1.Size = new System.Drawing.Size(661, 100);
            this.GrdLoanRequest1.TabIndex = 47;
            this.GrdLoanRequest1.Visible = false;
            this.GrdLoanRequest1.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLoanRequest11_CellContentClick);
            this.GrdLoanRequest1.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdLoanRequest1_RowsAdded);
            this.GrdLoanRequest1.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdLoanRequest1_RowsRemoved);
            // 
            // dataGridViewTextBoxColumn9
            // 
            this.dataGridViewTextBoxColumn9.HeaderText = "Loan Request No";
            this.dataGridViewTextBoxColumn9.Name = "dataGridViewTextBoxColumn9";
            this.dataGridViewTextBoxColumn9.ReadOnly = true;
            this.dataGridViewTextBoxColumn9.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn9.Width = 175;
            // 
            // dataGridViewTextBoxColumn10
            // 
            this.dataGridViewTextBoxColumn10.HeaderText = "Loan Request Date";
            this.dataGridViewTextBoxColumn10.Name = "dataGridViewTextBoxColumn10";
            this.dataGridViewTextBoxColumn10.ReadOnly = true;
            this.dataGridViewTextBoxColumn10.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn10.Width = 125;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Loan Amount";
            this.Column1.Name = "Column1";
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Edit";
            this.Column2.Image = ((System.Drawing.Image)(resources.GetObject("Column2.Image")));
            this.Column2.Name = "Column2";
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Delete";
            this.Column3.Image = ((System.Drawing.Image)(resources.GetObject("Column3.Image")));
            this.Column3.Name = "Column3";
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(242, 16);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(77, 15);
            this.LblSDate.TabIndex = 46;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(522, 13);
            this.DTP2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 21);
            this.DTP2.TabIndex = 45;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(216, 13);
            this.DTP1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 44;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(453, 13);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTo.MaxLength = 100;
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(88, 21);
            this.TxtTo.TabIndex = 43;
            this.TxtTo.Tag = "";
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(147, 13);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtFrom.MaxLength = 100;
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(88, 21);
            this.TxtFrom.TabIndex = 42;
            this.TxtFrom.Tag = "";
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(423, 16);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 41;
            this.LblTo.Text = "To :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFrom.Location = new System.Drawing.Point(102, 16);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 40;
            this.LblFrom.Text = "From :";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(284, 45);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 38;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblSLoanRequestNo
            // 
            this.LblSLoanRequestNo.AutoSize = true;
            this.LblSLoanRequestNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSLoanRequestNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSLoanRequestNo.Location = new System.Drawing.Point(36, 46);
            this.LblSLoanRequestNo.Name = "LblSLoanRequestNo";
            this.LblSLoanRequestNo.Size = new System.Drawing.Size(109, 15);
            this.LblSLoanRequestNo.TabIndex = 37;
            this.LblSLoanRequestNo.Text = "Loan Request No :";
            this.LblSLoanRequestNo.Visible = false;
            // 
            // TxtSLoanRequestNo
            // 
            this.TxtSLoanRequestNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSLoanRequestNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLoanRequestNo.Location = new System.Drawing.Point(147, 43);
            this.TxtSLoanRequestNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSLoanRequestNo.MaxLength = 50;
            this.TxtSLoanRequestNo.Name = "TxtSLoanRequestNo";
            this.TxtSLoanRequestNo.Size = new System.Drawing.Size(131, 21);
            this.TxtSLoanRequestNo.TabIndex = 36;
            this.TxtSLoanRequestNo.Tag = "";
            this.TxtSLoanRequestNo.Visible = false;
            this.TxtSLoanRequestNo.TextChanged += new System.EventHandler(this.TxtSLoanRequestNo_TextChanged);
            this.TxtSLoanRequestNo.DoubleClick += new System.EventHandler(this.TxtSLoanRequestNo_DoubleClick);
            this.TxtSLoanRequestNo.Enter += new System.EventHandler(this.TxtSLoanRequestNo_Enter);
            this.TxtSLoanRequestNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSLoanRequestNo_KeyDown);
            this.TxtSLoanRequestNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSLoanRequestNo_KeyPress);
            this.TxtSLoanRequestNo.Leave += new System.EventHandler(this.TxtSLoanRequestNo_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(573, 36);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 3;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LoanRequestNo
            // 
            this.LoanRequestNo.HeaderText = "Loan Request No";
            this.LoanRequestNo.Name = "LoanRequestNo";
            this.LoanRequestNo.ReadOnly = true;
            this.LoanRequestNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LoanRequestNo.Width = 175;
            // 
            // LoanRequestDate
            // 
            this.LoanRequestDate.HeaderText = "Loan Request Date";
            this.LoanRequestDate.Name = "LoanRequestDate";
            this.LoanRequestDate.ReadOnly = true;
            this.LoanRequestDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LoanRequestDate.Width = 125;
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Loan Request No";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 175;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Loan Request Date";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 125;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "Loan Request No";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            this.dataGridViewTextBoxColumn3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn3.Width = 175;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Loan Request Date";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            this.dataGridViewTextBoxColumn4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn4.Width = 125;
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.HeaderText = "Loan Request No";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.ReadOnly = true;
            this.dataGridViewTextBoxColumn5.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn5.Width = 175;
            // 
            // dataGridViewTextBoxColumn6
            // 
            this.dataGridViewTextBoxColumn6.HeaderText = "Loan Request Date";
            this.dataGridViewTextBoxColumn6.Name = "dataGridViewTextBoxColumn6";
            this.dataGridViewTextBoxColumn6.ReadOnly = true;
            this.dataGridViewTextBoxColumn6.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn6.Width = 125;
            // 
            // dataGridViewTextBoxColumn7
            // 
            this.dataGridViewTextBoxColumn7.HeaderText = "Loan Request No";
            this.dataGridViewTextBoxColumn7.Name = "dataGridViewTextBoxColumn7";
            this.dataGridViewTextBoxColumn7.ReadOnly = true;
            this.dataGridViewTextBoxColumn7.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn7.Width = 175;
            // 
            // dataGridViewTextBoxColumn8
            // 
            this.dataGridViewTextBoxColumn8.HeaderText = "Loan Request Date";
            this.dataGridViewTextBoxColumn8.Name = "dataGridViewTextBoxColumn8";
            this.dataGridViewTextBoxColumn8.ReadOnly = true;
            this.dataGridViewTextBoxColumn8.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn8.Width = 125;
            // 
            // FrmLoanRequest
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(732, 530);
            this.Controls.Add(this.TpLoanRequest);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmLoanRequest";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Loan Request";
            this.Activated += new System.EventHandler(this.FrmLoanRequest_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmLoanRequest_FormClosing);
            this.Load += new System.EventHandler(this.FrmLoanRequest_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmLoanRequest_KeyPress);
            this.TpLoanRequest.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.numericUpDownYY)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.numericUpDownMM)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSLoanRequest)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLoanRequest1)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TpLoanRequest;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.RichTextBox richTxtDescription;
        private System.Windows.Forms.TextBox TxtSubject;
        private System.Windows.Forms.TextBox TxtLoanAmount;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private System.Windows.Forms.Label LblLoanRequestNo;
        private System.Windows.Forms.Label LblSubject;
        private System.Windows.Forms.Label LblEmployeeName;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private System.Windows.Forms.Label LblEmployeeCode;
        private System.Windows.Forms.Label LblBalanceLeave;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.Label LblLoanAmount;
        private System.Windows.Forms.Label LblLoanRequestDate;
        private System.Windows.Forms.TextBox TxtLoanRequestNo;
        private System.Windows.Forms.TextBox TxtLoanRequestDate;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblSLoanRequestNo;
        private System.Windows.Forms.TextBox TxtSLoanRequestNo;
        private System.Windows.Forms.Button BtnShowAll;
        private DataGridViewEx GrdLoanRequest;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.NumericUpDown numericUpDownMM;
        private System.Windows.Forms.NumericUpDown numericUpDownYY;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DataGridViewTextBoxColumn LoanRequestNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn LoanRequestDate;
        private TNumEditDataGridViewColumn LoanAmount;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DateTimePicker DtpEff;
        private System.Windows.Forms.TextBox TxtEffectiveDate;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.CheckBox ChkEliglible;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtLoanEligibleAmt;
        private System.Windows.Forms.TextBox TxtRemarks;
        private System.Windows.Forms.Label Remarks;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn7;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn8;
        private DataGridViewEx GrdLoanRequest1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn9;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn10;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewImageColumn Column2;
        private System.Windows.Forms.DataGridViewImageColumn Column3;
        private System.Windows.Forms.Label s;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxSLoanRequest;
    }
}