namespace SWOT_MFG
{
    partial class FrmOrderReviewCheckList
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOrderReviewCheckList));
            this.TbCtrlAPQP = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtRemarks = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtCustomerName = new System.Windows.Forms.TextBox();
            this.TxtPartName = new System.Windows.Forms.TextBox();
            this.TxtPartNo = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtApprovedBy = new System.Windows.Forms.TextBox();
            this.TxtPreparedBy = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtDate = new System.Windows.Forms.DateTimePicker();
            this.TxtPoDate = new System.Windows.Forms.DateTimePicker();
            this.TxtDetails = new System.Windows.Forms.TextBox();
            this.label21 = new System.Windows.Forms.Label();
            this.CmbReg = new System.Windows.Forms.ComboBox();
            this.CmbPacking = new System.Windows.Forms.ComboBox();
            this.TxtContactPerson = new System.Windows.Forms.TextBox();
            this.CmbMode = new System.Windows.Forms.ComboBox();
            this.CmbDelivery = new System.Windows.Forms.ComboBox();
            this.label15 = new System.Windows.Forms.Label();
            this.label14 = new System.Windows.Forms.Label();
            this.label13 = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.label20 = new System.Windows.Forms.Label();
            this.label19 = new System.Windows.Forms.Label();
            this.label18 = new System.Windows.Forms.Label();
            this.label17 = new System.Windows.Forms.Label();
            this.CmbQuotedRate = new System.Windows.Forms.ComboBox();
            this.label16 = new System.Windows.Forms.Label();
            this.CmbTest = new System.Windows.Forms.ComboBox();
            this.CmbSupplied = new System.Windows.Forms.ComboBox();
            this.label6 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.label9 = new System.Windows.Forms.Label();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.LblCustName = new System.Windows.Forms.Label();
            this.LblCustCode = new System.Windows.Forms.Label();
            this.TxtCustomerCode = new System.Windows.Forms.TextBox();
            this.TxtIdentification = new System.Windows.Forms.TextBox();
            this.TxtCustPoNo = new System.Windows.Forms.TextBox();
            this.label39 = new System.Windows.Forms.Label();
            this.label40 = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.label24 = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdOrderReveiw = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblHelp2 = new System.Windows.Forms.Label();
            this.TxtSEntryNo = new System.Windows.Forms.TextBox();
            this.LblSIssNo = new System.Windows.Forms.Label();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TbCtrlAPQP.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOrderReveiw)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlAPQP
            // 
            this.TbCtrlAPQP.Controls.Add(this.Add);
            this.TbCtrlAPQP.Controls.Add(this.Edit);
            this.TbCtrlAPQP.Location = new System.Drawing.Point(3, 2);
            this.TbCtrlAPQP.Name = "TbCtrlAPQP";
            this.TbCtrlAPQP.SelectedIndex = 0;
            this.TbCtrlAPQP.Size = new System.Drawing.Size(795, 557);
            this.TbCtrlAPQP.TabIndex = 0;
            this.TbCtrlAPQP.SelectedIndexChanged += new System.EventHandler(this.TbCtrlAPQP_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(787, 531);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(333, 496);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 14;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(416, 496);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 15;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.TxtRemarks);
            this.groupBox1.Controls.Add(this.label8);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.TxtCustomerName);
            this.groupBox1.Controls.Add(this.TxtPartName);
            this.groupBox1.Controls.Add(this.TxtPartNo);
            this.groupBox1.Controls.Add(this.label7);
            this.groupBox1.Controls.Add(this.TxtApprovedBy);
            this.groupBox1.Controls.Add(this.TxtPreparedBy);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtDate);
            this.groupBox1.Controls.Add(this.TxtPoDate);
            this.groupBox1.Controls.Add(this.TxtDetails);
            this.groupBox1.Controls.Add(this.label21);
            this.groupBox1.Controls.Add(this.CmbReg);
            this.groupBox1.Controls.Add(this.CmbPacking);
            this.groupBox1.Controls.Add(this.TxtContactPerson);
            this.groupBox1.Controls.Add(this.CmbMode);
            this.groupBox1.Controls.Add(this.CmbDelivery);
            this.groupBox1.Controls.Add(this.label15);
            this.groupBox1.Controls.Add(this.label14);
            this.groupBox1.Controls.Add(this.label13);
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.label20);
            this.groupBox1.Controls.Add(this.label19);
            this.groupBox1.Controls.Add(this.label18);
            this.groupBox1.Controls.Add(this.label17);
            this.groupBox1.Controls.Add(this.CmbQuotedRate);
            this.groupBox1.Controls.Add(this.label16);
            this.groupBox1.Controls.Add(this.CmbTest);
            this.groupBox1.Controls.Add(this.CmbSupplied);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.label9);
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.label11);
            this.groupBox1.Controls.Add(this.LblCustName);
            this.groupBox1.Controls.Add(this.LblCustCode);
            this.groupBox1.Controls.Add(this.TxtCustomerCode);
            this.groupBox1.Controls.Add(this.TxtIdentification);
            this.groupBox1.Controls.Add(this.TxtCustPoNo);
            this.groupBox1.Controls.Add(this.label39);
            this.groupBox1.Controls.Add(this.label40);
            this.groupBox1.Controls.Add(this.LblHelp);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.label24);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Location = new System.Drawing.Point(0, 2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(779, 493);
            this.groupBox1.TabIndex = 7;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // TxtRemarks
            // 
            this.TxtRemarks.BackColor = System.Drawing.Color.White;
            this.TxtRemarks.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRemarks.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRemarks.Location = new System.Drawing.Point(396, 443);
            this.TxtRemarks.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtRemarks.Name = "TxtRemarks";
            this.TxtRemarks.Size = new System.Drawing.Size(360, 21);
            this.TxtRemarks.TabIndex = 19766;
            this.TxtRemarks.TabStop = false;
            this.TxtRemarks.Tag = "";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(722, 15);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(51, 14);
            this.label8.TabIndex = 19765;
            this.label8.Text = "Press F1";
            this.label8.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(703, 62);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(13, 15);
            this.label5.TabIndex = 19764;
            this.label5.Text = "*";
            // 
            // TxtCustomerName
            // 
            this.TxtCustomerName.BackColor = System.Drawing.Color.LightGray;
            this.TxtCustomerName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomerName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustomerName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustomerName.Location = new System.Drawing.Point(503, 86);
            this.TxtCustomerName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtCustomerName.Name = "TxtCustomerName";
            this.TxtCustomerName.ReadOnly = true;
            this.TxtCustomerName.Size = new System.Drawing.Size(194, 21);
            this.TxtCustomerName.TabIndex = 19763;
            this.TxtCustomerName.TabStop = false;
            this.TxtCustomerName.Tag = "";
            // 
            // TxtPartName
            // 
            this.TxtPartName.BackColor = System.Drawing.Color.LightGray;
            this.TxtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPartName.Location = new System.Drawing.Point(502, 62);
            this.TxtPartName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtPartName.Name = "TxtPartName";
            this.TxtPartName.ReadOnly = true;
            this.TxtPartName.Size = new System.Drawing.Size(195, 21);
            this.TxtPartName.TabIndex = 19762;
            this.TxtPartName.TabStop = false;
            this.TxtPartName.Tag = "";
            // 
            // TxtPartNo
            // 
            this.TxtPartNo.BackColor = System.Drawing.Color.White;
            this.TxtPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPartNo.Location = new System.Drawing.Point(394, 62);
            this.TxtPartNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtPartNo.Name = "TxtPartNo";
            this.TxtPartNo.ReadOnly = true;
            this.TxtPartNo.Size = new System.Drawing.Size(114, 21);
            this.TxtPartNo.TabIndex = 19761;
            this.TxtPartNo.TabStop = false;
            this.TxtPartNo.Tag = "";
            this.TxtPartNo.DoubleClick += new System.EventHandler(this.TxtPartNo_DoubleClick);
            this.TxtPartNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartNo_KeyDown);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(330, 64);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(54, 15);
            this.label7.TabIndex = 19760;
            this.label7.Text = "Part No :";
            // 
            // TxtApprovedBy
            // 
            this.TxtApprovedBy.BackColor = System.Drawing.Color.White;
            this.TxtApprovedBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtApprovedBy.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtApprovedBy.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtApprovedBy.Location = new System.Drawing.Point(569, 468);
            this.TxtApprovedBy.Margin = new System.Windows.Forms.Padding(4);
            this.TxtApprovedBy.Name = "TxtApprovedBy";
            this.TxtApprovedBy.ReadOnly = true;
            this.TxtApprovedBy.Size = new System.Drawing.Size(187, 21);
            this.TxtApprovedBy.TabIndex = 19758;
            this.TxtApprovedBy.TabStop = false;
            this.TxtApprovedBy.Tag = "S Reviewed By";
            this.TxtApprovedBy.DoubleClick += new System.EventHandler(this.TxtApprovedBy_DoubleClick);
            this.TxtApprovedBy.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtApprovedBy_KeyDown);
            this.TxtApprovedBy.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtApprovedBy_KeyPress);
            // 
            // TxtPreparedBy
            // 
            this.TxtPreparedBy.BackColor = System.Drawing.Color.LightGray;
            this.TxtPreparedBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPreparedBy.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPreparedBy.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPreparedBy.Location = new System.Drawing.Point(96, 462);
            this.TxtPreparedBy.Margin = new System.Windows.Forms.Padding(4);
            this.TxtPreparedBy.Name = "TxtPreparedBy";
            this.TxtPreparedBy.ReadOnly = true;
            this.TxtPreparedBy.Size = new System.Drawing.Size(187, 21);
            this.TxtPreparedBy.TabIndex = 19757;
            this.TxtPreparedBy.TabStop = false;
            this.TxtPreparedBy.Tag = "S Reviewed By";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(8, 464);
            this.label2.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(80, 15);
            this.label2.TabIndex = 19756;
            this.label2.Text = "Prepared By :";
            // 
            // TxtDate
            // 
            this.TxtDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDate.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.TxtDate.Location = new System.Drawing.Point(96, 435);
            this.TxtDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(105, 23);
            this.TxtDate.TabIndex = 19;
            // 
            // TxtPoDate
            // 
            this.TxtPoDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPoDate.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.TxtPoDate.Location = new System.Drawing.Point(394, 134);
            this.TxtPoDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtPoDate.Name = "TxtPoDate";
            this.TxtPoDate.Size = new System.Drawing.Size(105, 23);
            this.TxtPoDate.TabIndex = 7;
            // 
            // TxtDetails
            // 
            this.TxtDetails.BackColor = System.Drawing.Color.White;
            this.TxtDetails.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDetails.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDetails.Location = new System.Drawing.Point(396, 385);
            this.TxtDetails.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtDetails.Name = "TxtDetails";
            this.TxtDetails.Size = new System.Drawing.Size(360, 21);
            this.TxtDetails.TabIndex = 16;
            this.TxtDetails.TabStop = false;
            this.TxtDetails.Tag = "";
            // 
            // label21
            // 
            this.label21.AutoSize = true;
            this.label21.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label21.ForeColor = System.Drawing.Color.Black;
            this.label21.Location = new System.Drawing.Point(258, 385);
            this.label21.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label21.Name = "label21";
            this.label21.Size = new System.Drawing.Size(127, 15);
            this.label21.TabIndex = 19755;
            this.label21.Text = "If any, Specify Details :";
            // 
            // CmbReg
            // 
            this.CmbReg.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbReg.FormattingEnabled = true;
            this.CmbReg.Items.AddRange(new object[] {
            "Yes",
            "No"});
            this.CmbReg.Location = new System.Drawing.Point(394, 355);
            this.CmbReg.Name = "CmbReg";
            this.CmbReg.Size = new System.Drawing.Size(131, 23);
            this.CmbReg.TabIndex = 15;
            this.CmbReg.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbReg_KeyPress);
            // 
            // CmbPacking
            // 
            this.CmbPacking.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbPacking.FormattingEnabled = true;
            this.CmbPacking.Items.AddRange(new object[] {
            "Yes",
            "No"});
            this.CmbPacking.Location = new System.Drawing.Point(396, 413);
            this.CmbPacking.Name = "CmbPacking";
            this.CmbPacking.Size = new System.Drawing.Size(131, 23);
            this.CmbPacking.TabIndex = 17;
            this.CmbPacking.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbPacking_KeyPress);
            // 
            // TxtContactPerson
            // 
            this.TxtContactPerson.BackColor = System.Drawing.Color.White;
            this.TxtContactPerson.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtContactPerson.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtContactPerson.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtContactPerson.Location = new System.Drawing.Point(394, 329);
            this.TxtContactPerson.Margin = new System.Windows.Forms.Padding(4);
            this.TxtContactPerson.Name = "TxtContactPerson";
            this.TxtContactPerson.Size = new System.Drawing.Size(163, 21);
            this.TxtContactPerson.TabIndex = 14;
            this.TxtContactPerson.TabStop = false;
            this.TxtContactPerson.Tag = "";
            // 
            // CmbMode
            // 
            this.CmbMode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbMode.FormattingEnabled = true;
            this.CmbMode.Items.AddRange(new object[] {
            "To Pay",
            "Paid Basis"});
            this.CmbMode.Location = new System.Drawing.Point(395, 302);
            this.CmbMode.Name = "CmbMode";
            this.CmbMode.Size = new System.Drawing.Size(131, 23);
            this.CmbMode.TabIndex = 13;
            this.CmbMode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbMode_KeyPress);
            // 
            // CmbDelivery
            // 
            this.CmbDelivery.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbDelivery.FormattingEnabled = true;
            this.CmbDelivery.Items.AddRange(new object[] {
            "Yes",
            "No"});
            this.CmbDelivery.Location = new System.Drawing.Point(395, 276);
            this.CmbDelivery.Name = "CmbDelivery";
            this.CmbDelivery.Size = new System.Drawing.Size(131, 23);
            this.CmbDelivery.TabIndex = 12;
            this.CmbDelivery.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbDelivery_KeyPress);
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.ForeColor = System.Drawing.Color.Black;
            this.label15.Location = new System.Drawing.Point(478, 470);
            this.label15.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(83, 15);
            this.label15.TabIndex = 19744;
            this.label15.Text = "Reveiwed By :";
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.ForeColor = System.Drawing.Color.Black;
            this.label14.Location = new System.Drawing.Point(49, 435);
            this.label14.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(39, 15);
            this.label14.TabIndex = 19743;
            this.label14.Text = "Date :";
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.ForeColor = System.Drawing.Color.Black;
            this.label13.Location = new System.Drawing.Point(278, 443);
            this.label13.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(106, 15);
            this.label13.TabIndex = 19742;
            this.label13.Text = "Review Remarks :";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.ForeColor = System.Drawing.Color.Black;
            this.label12.Location = new System.Drawing.Point(253, 416);
            this.label12.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(132, 15);
            this.label12.TabIndex = 19741;
            this.label12.Text = "Packing Requirement :";
            // 
            // label20
            // 
            this.label20.AutoSize = true;
            this.label20.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label20.ForeColor = System.Drawing.Color.Black;
            this.label20.Location = new System.Drawing.Point(8, 355);
            this.label20.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label20.Name = "label20";
            this.label20.Size = new System.Drawing.Size(377, 15);
            this.label20.TabIndex = 19740;
            this.label20.Text = "Whether any Statutory Regulatory Requirement apply to the product :";
            // 
            // label19
            // 
            this.label19.AutoSize = true;
            this.label19.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label19.ForeColor = System.Drawing.Color.Black;
            this.label19.Location = new System.Drawing.Point(252, 329);
            this.label19.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label19.Name = "label19";
            this.label19.Size = new System.Drawing.Size(133, 15);
            this.label19.TabIndex = 19739;
            this.label19.Text = "Contact Person Name :";
            // 
            // label18
            // 
            this.label18.AutoSize = true;
            this.label18.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label18.ForeColor = System.Drawing.Color.Black;
            this.label18.Location = new System.Drawing.Point(280, 305);
            this.label18.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label18.Name = "label18";
            this.label18.Size = new System.Drawing.Size(104, 15);
            this.label18.TabIndex = 19738;
            this.label18.Text = "Mode of Delivery :";
            // 
            // label17
            // 
            this.label17.AutoSize = true;
            this.label17.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label17.ForeColor = System.Drawing.Color.Black;
            this.label17.Location = new System.Drawing.Point(181, 276);
            this.label17.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label17.Name = "label17";
            this.label17.Size = new System.Drawing.Size(203, 15);
            this.label17.TabIndex = 19737;
            this.label17.Text = "Delivery Schedule acceptable to us :";
            // 
            // CmbQuotedRate
            // 
            this.CmbQuotedRate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbQuotedRate.FormattingEnabled = true;
            this.CmbQuotedRate.Items.AddRange(new object[] {
            "Yes",
            "No"});
            this.CmbQuotedRate.Location = new System.Drawing.Point(395, 247);
            this.CmbQuotedRate.Name = "CmbQuotedRate";
            this.CmbQuotedRate.Size = new System.Drawing.Size(131, 23);
            this.CmbQuotedRate.TabIndex = 11;
            this.CmbQuotedRate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbQuotedRate_KeyPress);
            // 
            // label16
            // 
            this.label16.AutoSize = true;
            this.label16.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label16.ForeColor = System.Drawing.Color.Black;
            this.label16.Location = new System.Drawing.Point(98, 247);
            this.label16.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label16.Name = "label16";
            this.label16.Size = new System.Drawing.Size(287, 15);
            this.label16.TabIndex = 19735;
            this.label16.Text = "Whether Quoted Rate is accepted by the Customer :";
            // 
            // CmbTest
            // 
            this.CmbTest.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbTest.FormattingEnabled = true;
            this.CmbTest.Items.AddRange(new object[] {
            "Yes",
            "No"});
            this.CmbTest.Location = new System.Drawing.Point(395, 218);
            this.CmbTest.Name = "CmbTest";
            this.CmbTest.Size = new System.Drawing.Size(131, 23);
            this.CmbTest.TabIndex = 10;
            this.CmbTest.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbTest_KeyPress);
            // 
            // CmbSupplied
            // 
            this.CmbSupplied.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbSupplied.Items.AddRange(new object[] {
            "Yes",
            "No"});
            this.CmbSupplied.Location = new System.Drawing.Point(395, 189);
            this.CmbSupplied.Name = "CmbSupplied";
            this.CmbSupplied.Size = new System.Drawing.Size(131, 23);
            this.CmbSupplied.TabIndex = 9;
            this.CmbSupplied.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbSupplied_KeyPress);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Black;
            this.label6.Location = new System.Drawing.Point(98, 218);
            this.label6.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(286, 15);
            this.label6.TabIndex = 19731;
            this.label6.Text = "Requirement of Inspection Report / Test Certificate :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(150, 189);
            this.label1.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(236, 15);
            this.label1.TabIndex = 19720;
            this.label1.Text = "Any Products to be Supplied by Customer :";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Blue;
            this.label9.Location = new System.Drawing.Point(703, 14);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(13, 15);
            this.label9.TabIndex = 19719;
            this.label9.Text = "*";
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Enabled = false;
            this.TxtAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.Location = new System.Drawing.Point(459, 38);
            this.TxtAccYear.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.Size = new System.Drawing.Size(77, 21);
            this.TxtAccYear.TabIndex = 4;
            this.TxtAccYear.TabStop = false;
            this.TxtAccYear.Tag = "S Account Year";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(594, 118);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(13, 15);
            this.label4.TabIndex = 19713;
            this.label4.Text = "*";
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.ForeColor = System.Drawing.Color.Blue;
            this.label11.Location = new System.Drawing.Point(544, 38);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(13, 15);
            this.label11.TabIndex = 19711;
            this.label11.Text = "*";
            // 
            // LblCustName
            // 
            this.LblCustName.AutoSize = true;
            this.LblCustName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustName.ForeColor = System.Drawing.Color.Black;
            this.LblCustName.Location = new System.Drawing.Point(283, 134);
            this.LblCustName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblCustName.Name = "LblCustName";
            this.LblCustName.Size = new System.Drawing.Size(103, 15);
            this.LblCustName.TabIndex = 19708;
            this.LblCustName.Text = "Product Ordered :";
            // 
            // LblCustCode
            // 
            this.LblCustCode.AutoSize = true;
            this.LblCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustCode.ForeColor = System.Drawing.Color.Black;
            this.LblCustCode.Location = new System.Drawing.Point(281, 88);
            this.LblCustCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblCustCode.Name = "LblCustCode";
            this.LblCustCode.Size = new System.Drawing.Size(103, 15);
            this.LblCustCode.TabIndex = 19707;
            this.LblCustCode.Text = "Customer Name :";
            // 
            // TxtCustomerCode
            // 
            this.TxtCustomerCode.BackColor = System.Drawing.Color.LightGray;
            this.TxtCustomerCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomerCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustomerCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustomerCode.Location = new System.Drawing.Point(395, 86);
            this.TxtCustomerCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtCustomerCode.Name = "TxtCustomerCode";
            this.TxtCustomerCode.ReadOnly = true;
            this.TxtCustomerCode.Size = new System.Drawing.Size(113, 21);
            this.TxtCustomerCode.TabIndex = 5;
            this.TxtCustomerCode.TabStop = false;
            this.TxtCustomerCode.Tag = "";
            this.TxtCustomerCode.DoubleClick += new System.EventHandler(this.TxtCustomerCode_DoubleClick);
            this.TxtCustomerCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustomerCode_KeyDown);
            this.TxtCustomerCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustomerCode_KeyPress);
            // 
            // TxtIdentification
            // 
            this.TxtIdentification.BackColor = System.Drawing.Color.White;
            this.TxtIdentification.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtIdentification.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtIdentification.Location = new System.Drawing.Point(395, 161);
            this.TxtIdentification.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtIdentification.Name = "TxtIdentification";
            this.TxtIdentification.Size = new System.Drawing.Size(304, 21);
            this.TxtIdentification.TabIndex = 8;
            this.TxtIdentification.TabStop = false;
            this.TxtIdentification.Tag = "";
            // 
            // TxtCustPoNo
            // 
            this.TxtCustPoNo.BackColor = System.Drawing.Color.White;
            this.TxtCustPoNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustPoNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustPoNo.Location = new System.Drawing.Point(394, 111);
            this.TxtCustPoNo.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtCustPoNo.Name = "TxtCustPoNo";
            this.TxtCustPoNo.Size = new System.Drawing.Size(190, 21);
            this.TxtCustPoNo.TabIndex = 6;
            this.TxtCustPoNo.Tag = "";
            this.TxtCustPoNo.DoubleClick += new System.EventHandler(this.TxtCustPoNo_DoubleClick);
            this.TxtCustPoNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustPoNo_KeyDown);
            // 
            // label39
            // 
            this.label39.AutoSize = true;
            this.label39.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label39.ForeColor = System.Drawing.Color.Black;
            this.label39.Location = new System.Drawing.Point(144, 163);
            this.label39.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label39.Name = "label39";
            this.label39.Size = new System.Drawing.Size(241, 15);
            this.label39.TabIndex = 19704;
            this.label39.Text = "Requirement of Traceability / Identification :";
            // 
            // label40
            // 
            this.label40.AutoSize = true;
            this.label40.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label40.ForeColor = System.Drawing.Color.Black;
            this.label40.Location = new System.Drawing.Point(212, 111);
            this.label40.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label40.Name = "label40";
            this.label40.Size = new System.Drawing.Size(174, 15);
            this.label40.TabIndex = 19703;
            this.label40.Text = "Customer Purchase Order No :";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(722, 65);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(51, 14);
            this.LblHelp.TabIndex = 126;
            this.LblHelp.Text = "Press F1";
            this.LblHelp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(477, 14);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(220, 21);
            this.TxtLocationName.TabIndex = 2;
            this.TxtLocationName.TabStop = false;
            // 
            // label24
            // 
            this.label24.AutoSize = true;
            this.label24.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label24.Location = new System.Drawing.Point(295, 15);
            this.label24.Name = "label24";
            this.label24.Size = new System.Drawing.Size(92, 15);
            this.label24.TabIndex = 19700;
            this.label24.Text = "Location Code :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(394, 14);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(88, 21);
            this.TxtLocationCode.TabIndex = 1;
            this.TxtLocationCode.Tag = "S Location";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Enabled = false;
            this.TxtEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryNo.Location = new System.Drawing.Point(394, 38);
            this.TxtEntryNo.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(74, 21);
            this.TxtEntryNo.TabIndex = 3;
            this.TxtEntryNo.TabStop = false;
            this.TxtEntryNo.Tag = "S Entry No";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(327, 40);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(59, 15);
            this.label3.TabIndex = 19698;
            this.label3.Text = "Entry No :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.GrdOrderReveiw);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.LblHelp2);
            this.Edit.Controls.Add(this.TxtSEntryNo);
            this.Edit.Controls.Add(this.LblSIssNo);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(787, 531);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // GrdOrderReveiw
            // 
            this.GrdOrderReveiw.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdOrderReveiw.ColumnInfo = resources.GetString("GrdOrderReveiw.ColumnInfo");
            this.GrdOrderReveiw.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdOrderReveiw.Location = new System.Drawing.Point(16, 99);
            this.GrdOrderReveiw.Name = "GrdOrderReveiw";
            this.GrdOrderReveiw.Rows.Count = 2;
            this.GrdOrderReveiw.Rows.DefaultSize = 20;
            this.GrdOrderReveiw.Size = new System.Drawing.Size(755, 476);
            this.GrdOrderReveiw.StyleInfo = resources.GetString("GrdOrderReveiw.StyleInfo");
            this.GrdOrderReveiw.TabIndex = 19730;
            this.GrdOrderReveiw.TabStop = false;
            this.GrdOrderReveiw.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdOrderReveiw_MouseClick);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(569, 37);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(90, 32);
            this.BtnShowAll.TabIndex = 19729;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblHelp2
            // 
            this.LblHelp2.AutoSize = true;
            this.LblHelp2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblHelp2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp2.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp2.Location = new System.Drawing.Point(459, 46);
            this.LblHelp2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblHelp2.Name = "LblHelp2";
            this.LblHelp2.Size = new System.Drawing.Size(102, 15);
            this.LblHelp2.TabIndex = 19727;
            this.LblHelp2.Text = "Press F1 For Help";
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSEntryNo.Location = new System.Drawing.Point(292, 44);
            this.TxtSEntryNo.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.TxtSEntryNo.Name = "TxtSEntryNo";
            this.TxtSEntryNo.Size = new System.Drawing.Size(159, 23);
            this.TxtSEntryNo.TabIndex = 19726;
            this.TxtSEntryNo.Tag = "";
            this.TxtSEntryNo.TextChanged += new System.EventHandler(this.TxtSEntryNo_TextChanged);
            this.TxtSEntryNo.DoubleClick += new System.EventHandler(this.TxtSEntryNo_DoubleClick);
            this.TxtSEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEntryNo_KeyDown);
            this.TxtSEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEntryNo_KeyPress);
            // 
            // LblSIssNo
            // 
            this.LblSIssNo.AutoSize = true;
            this.LblSIssNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSIssNo.Location = new System.Drawing.Point(225, 46);
            this.LblSIssNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSIssNo.Name = "LblSIssNo";
            this.LblSIssNo.Size = new System.Drawing.Size(59, 15);
            this.LblSIssNo.TabIndex = 19725;
            this.LblSIssNo.Text = "Entry No :";
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "Customer PoNo";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.Width = 150;
            // 
            // FrmOrderReviewCheckList
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(797, 551);
            this.Controls.Add(this.TbCtrlAPQP);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOrderReviewCheckList";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Order Review CheckList";
            this.Load += new System.EventHandler(this.FrmOrderReviewCheckList_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmOrderReviewCheckList_KeyPress);
            this.TbCtrlAPQP.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOrderReveiw)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlAPQP;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.Label LblCustName;
        private System.Windows.Forms.Label LblCustCode;
        private System.Windows.Forms.TextBox TxtCustomerCode;
        private System.Windows.Forms.TextBox TxtIdentification;
        private System.Windows.Forms.TextBox TxtCustPoNo;
        private System.Windows.Forms.Label label39;
        private System.Windows.Forms.Label label40;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtDetails;
        private System.Windows.Forms.Label label21;
        private System.Windows.Forms.ComboBox CmbReg;
        private System.Windows.Forms.ComboBox CmbPacking;
        private System.Windows.Forms.TextBox TxtContactPerson;
        private System.Windows.Forms.ComboBox CmbMode;
        private System.Windows.Forms.ComboBox CmbDelivery;
        private System.Windows.Forms.Label label15;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Label label20;
        private System.Windows.Forms.Label label19;
        private System.Windows.Forms.Label label18;
        private System.Windows.Forms.Label label17;
        private System.Windows.Forms.ComboBox CmbQuotedRate;
        private System.Windows.Forms.Label label16;
        private System.Windows.Forms.ComboBox CmbTest;
        private System.Windows.Forms.ComboBox CmbSupplied;
        private System.Windows.Forms.Label label24;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblHelp2;
        private System.Windows.Forms.TextBox TxtSEntryNo;
        private System.Windows.Forms.Label LblSIssNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdOrderReveiw;
        private System.Windows.Forms.DateTimePicker TxtDate;
        private System.Windows.Forms.DateTimePicker TxtPoDate;
        private System.Windows.Forms.TextBox TxtApprovedBy;
        private System.Windows.Forms.TextBox TxtPreparedBy;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtCustomerName;
        private System.Windows.Forms.TextBox TxtPartName;
        private System.Windows.Forms.TextBox TxtPartNo;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtRemarks;

    }
}