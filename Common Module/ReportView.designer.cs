namespace SWOT_MFG
{
    partial class ReportView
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(ReportView));
            this.CmbField = new System.Windows.Forms.ComboBox();
            this.CmbCondition = new System.Windows.Forms.ComboBox();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label1 = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.CmbReport = new System.Windows.Forms.ComboBox();
            this.button3 = new System.Windows.Forms.Button();
            this.DTP4 = new System.Windows.Forms.DateTimePicker();
            this.DTP3 = new System.Windows.Forms.DateTimePicker();
            this.RemitdrpDataType = new System.Windows.Forms.ComboBox();
            this.RTxtHidGenQryMir = new System.Windows.Forms.TextBox();
            this.RTxtHidGenQry = new System.Windows.Forms.TextBox();
            this.RemitTxtGenQry = new System.Windows.Forms.TextBox();
            this.button4 = new System.Windows.Forms.Button();
            this.button5 = new System.Windows.Forms.Button();
            this.button6 = new System.Windows.Forms.Button();
            this.BtnAppend = new System.Windows.Forms.Button();
            this.CmbOrder = new System.Windows.Forms.ComboBox();
            this.CmbSField = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.CmbTable = new System.Windows.Forms.ComboBox();
            this.rbtnOR = new System.Windows.Forms.RadioButton();
            this.rbtnAND = new System.Windows.Forms.RadioButton();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.FlexGrdCustEnquiry = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.CmbPageSize = new System.Windows.Forms.ComboBox();
            this.label19 = new System.Windows.Forms.Label();
            this.lblPageDesc = new System.Windows.Forms.Label();
            this.TxtPageNo = new System.Windows.Forms.TextBox();
            this.BtnGo = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.Page = new System.Windows.Forms.Label();
            this.groupBox6 = new System.Windows.Forms.GroupBox();
            this.RemitTxtQryVal = new System.Windows.Forms.TextBox();
            this.RemittxtBetween = new System.Windows.Forms.TextBox();
            this.TxtAccName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.groupBox3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexGrdCustEnquiry)).BeginInit();
            this.groupBox6.SuspendLayout();
            this.SuspendLayout();
            // 
            // CmbField
            // 
            this.CmbField.FormattingEnabled = true;
            this.CmbField.Location = new System.Drawing.Point(272, 35);
            this.CmbField.Name = "CmbField";
            this.CmbField.Size = new System.Drawing.Size(121, 23);
            this.CmbField.TabIndex = 47;
            this.CmbField.SelectedIndexChanged += new System.EventHandler(this.CmbField_SelectedIndexChanged);
            this.CmbField.Click += new System.EventHandler(this.CmbField_Click);
            this.CmbField.Leave += new System.EventHandler(this.CmbField_Leave);
            // 
            // CmbCondition
            // 
            this.CmbCondition.FormattingEnabled = true;
            this.CmbCondition.Items.AddRange(new object[] {
            "is equal to",
            "is not equal to",
            "Greater Then Or Equal To",
            "less than or equal to",
            "between"});
            this.CmbCondition.Location = new System.Drawing.Point(396, 35);
            this.CmbCondition.Name = "CmbCondition";
            this.CmbCondition.Size = new System.Drawing.Size(227, 23);
            this.CmbCondition.TabIndex = 48;
            this.CmbCondition.SelectedIndexChanged += new System.EventHandler(this.CmbCondition_SelectedIndexChanged);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.TxtAccName);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.button1);
            this.groupBox1.Controls.Add(this.CmbReport);
            this.groupBox1.Controls.Add(this.button3);
            this.groupBox1.Controls.Add(this.DTP4);
            this.groupBox1.Controls.Add(this.DTP3);
            this.groupBox1.Controls.Add(this.RemitdrpDataType);
            this.groupBox1.Controls.Add(this.RTxtHidGenQryMir);
            this.groupBox1.Controls.Add(this.RemittxtBetween);
            this.groupBox1.Controls.Add(this.RTxtHidGenQry);
            this.groupBox1.Controls.Add(this.RemitTxtGenQry);
            this.groupBox1.Controls.Add(this.button4);
            this.groupBox1.Controls.Add(this.button5);
            this.groupBox1.Controls.Add(this.button6);
            this.groupBox1.Controls.Add(this.BtnAppend);
            this.groupBox1.Controls.Add(this.CmbOrder);
            this.groupBox1.Controls.Add(this.CmbSField);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.CmbTable);
            this.groupBox1.Controls.Add(this.rbtnOR);
            this.groupBox1.Controls.Add(this.rbtnAND);
            this.groupBox1.Controls.Add(this.CmbField);
            this.groupBox1.Controls.Add(this.CmbCondition);
            this.groupBox1.Controls.Add(this.RemitTxtQryVal);
            this.groupBox1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox1.Location = new System.Drawing.Point(6, 2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1136, 149);
            this.groupBox1.TabIndex = 49;
            this.groupBox1.TabStop = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(613, 69);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(35, 15);
            this.label1.TabIndex = 66;
            this.label1.Text = "Sort :";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(783, 99);
            this.button1.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(90, 32);
            this.button1.TabIndex = 65;
            this.button1.Text = "&ExportExcel";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // CmbReport
            // 
            this.CmbReport.FormattingEnabled = true;
            this.CmbReport.Items.AddRange(new object[] {
            "CashPayment Report",
            "CashReceipt Report",
            "BankPayment Report",
            "BankReceipt Report"});
            this.CmbReport.Location = new System.Drawing.Point(17, 35);
            this.CmbReport.Name = "CmbReport";
            this.CmbReport.Size = new System.Drawing.Size(121, 23);
            this.CmbReport.TabIndex = 63;
            this.CmbReport.SelectedIndexChanged += new System.EventHandler(this.CmbReport_SelectedIndexChanged);
            // 
            // button3
            // 
            this.button3.BackColor = System.Drawing.Color.White;
            this.button3.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button3.BackgroundImage")));
            this.button3.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button3.ForeColor = System.Drawing.Color.White;
            this.button3.Location = new System.Drawing.Point(873, 100);
            this.button3.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(90, 31);
            this.button3.TabIndex = 50;
            this.button3.Text = "&ShowAll";
            this.button3.UseVisualStyleBackColor = false;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // DTP4
            // 
            this.DTP4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP4.Location = new System.Drawing.Point(883, 32);
            this.DTP4.Margin = new System.Windows.Forms.Padding(4);
            this.DTP4.Name = "DTP4";
            this.DTP4.Size = new System.Drawing.Size(18, 23);
            this.DTP4.TabIndex = 62;
            this.DTP4.TabStop = false;
            this.DTP4.ValueChanged += new System.EventHandler(this.DTP4_ValueChanged);
            this.DTP4.Validated += new System.EventHandler(this.DTP4_Validated);
            // 
            // DTP3
            // 
            this.DTP3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP3.Location = new System.Drawing.Point(744, 33);
            this.DTP3.Margin = new System.Windows.Forms.Padding(4);
            this.DTP3.Name = "DTP3";
            this.DTP3.Size = new System.Drawing.Size(18, 23);
            this.DTP3.TabIndex = 61;
            this.DTP3.TabStop = false;
            this.DTP3.ValueChanged += new System.EventHandler(this.DTP3_ValueChanged);
            this.DTP3.Validated += new System.EventHandler(this.DTP3_Validated);
            // 
            // RemitdrpDataType
            // 
            this.RemitdrpDataType.FormattingEnabled = true;
            this.RemitdrpDataType.Location = new System.Drawing.Point(780, 62);
            this.RemitdrpDataType.Name = "RemitdrpDataType";
            this.RemitdrpDataType.Size = new System.Drawing.Size(121, 23);
            this.RemitdrpDataType.TabIndex = 60;
            this.RemitdrpDataType.Visible = false;
            // 
            // RTxtHidGenQryMir
            // 
            this.RTxtHidGenQryMir.BackColor = System.Drawing.Color.White;
            this.RTxtHidGenQryMir.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.RTxtHidGenQryMir.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.RTxtHidGenQryMir.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.RTxtHidGenQryMir.ForeColor = System.Drawing.SystemColors.WindowText;
            this.RTxtHidGenQryMir.Location = new System.Drawing.Point(953, 61);
            this.RTxtHidGenQryMir.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.RTxtHidGenQryMir.MaxLength = 25;
            this.RTxtHidGenQryMir.Name = "RTxtHidGenQryMir";
            this.RTxtHidGenQryMir.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.RTxtHidGenQryMir.Size = new System.Drawing.Size(38, 23);
            this.RTxtHidGenQryMir.TabIndex = 59;
            this.RTxtHidGenQryMir.Tag = "";
            this.RTxtHidGenQryMir.Visible = false;
            // 
            // RTxtHidGenQry
            // 
            this.RTxtHidGenQry.BackColor = System.Drawing.Color.White;
            this.RTxtHidGenQry.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.RTxtHidGenQry.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.RTxtHidGenQry.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.RTxtHidGenQry.ForeColor = System.Drawing.SystemColors.WindowText;
            this.RTxtHidGenQry.Location = new System.Drawing.Point(908, 61);
            this.RTxtHidGenQry.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.RTxtHidGenQry.MaxLength = 25;
            this.RTxtHidGenQry.Name = "RTxtHidGenQry";
            this.RTxtHidGenQry.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.RTxtHidGenQry.Size = new System.Drawing.Size(38, 23);
            this.RTxtHidGenQry.TabIndex = 57;
            this.RTxtHidGenQry.Tag = "";
            this.RTxtHidGenQry.Visible = false;
            // 
            // RemitTxtGenQry
            // 
            this.RemitTxtGenQry.BackColor = System.Drawing.Color.White;
            this.RemitTxtGenQry.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.RemitTxtGenQry.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.RemitTxtGenQry.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.RemitTxtGenQry.ForeColor = System.Drawing.SystemColors.WindowText;
            this.RemitTxtGenQry.Location = new System.Drawing.Point(17, 61);
            this.RemitTxtGenQry.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.RemitTxtGenQry.MaxLength = 25;
            this.RemitTxtGenQry.Multiline = true;
            this.RemitTxtGenQry.Name = "RemitTxtGenQry";
            this.RemitTxtGenQry.ReadOnly = true;
            this.RemitTxtGenQry.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.RemitTxtGenQry.Size = new System.Drawing.Size(376, 66);
            this.RemitTxtGenQry.TabIndex = 55;
            this.RemitTxtGenQry.Tag = "";
            // 
            // button4
            // 
            this.button4.BackColor = System.Drawing.Color.White;
            this.button4.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button4.BackgroundImage")));
            this.button4.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button4.ForeColor = System.Drawing.Color.White;
            this.button4.Location = new System.Drawing.Point(693, 99);
            this.button4.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button4.Name = "button4";
            this.button4.Size = new System.Drawing.Size(90, 32);
            this.button4.TabIndex = 51;
            this.button4.Text = "&Cancel";
            this.button4.UseVisualStyleBackColor = false;
            this.button4.Click += new System.EventHandler(this.button4_Click);
            // 
            // button5
            // 
            this.button5.BackColor = System.Drawing.Color.White;
            this.button5.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button5.BackgroundImage")));
            this.button5.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button5.ForeColor = System.Drawing.Color.White;
            this.button5.Location = new System.Drawing.Point(603, 99);
            this.button5.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button5.Name = "button5";
            this.button5.Size = new System.Drawing.Size(90, 32);
            this.button5.TabIndex = 52;
            this.button5.Text = "&Filter";
            this.button5.UseVisualStyleBackColor = false;
            this.button5.Click += new System.EventHandler(this.button5_Click);
            // 
            // button6
            // 
            this.button6.BackColor = System.Drawing.Color.White;
            this.button6.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button6.BackgroundImage")));
            this.button6.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button6.ForeColor = System.Drawing.Color.White;
            this.button6.Location = new System.Drawing.Point(513, 99);
            this.button6.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button6.Name = "button6";
            this.button6.Size = new System.Drawing.Size(90, 32);
            this.button6.TabIndex = 53;
            this.button6.Text = "&Clear";
            this.button6.UseVisualStyleBackColor = false;
            this.button6.Click += new System.EventHandler(this.button6_Click);
            // 
            // BtnAppend
            // 
            this.BtnAppend.BackColor = System.Drawing.Color.White;
            this.BtnAppend.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnAppend.BackgroundImage")));
            this.BtnAppend.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnAppend.ForeColor = System.Drawing.Color.White;
            this.BtnAppend.Location = new System.Drawing.Point(423, 99);
            this.BtnAppend.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnAppend.Name = "BtnAppend";
            this.BtnAppend.Size = new System.Drawing.Size(90, 32);
            this.BtnAppend.TabIndex = 54;
            this.BtnAppend.Text = "&Append";
            this.BtnAppend.UseVisualStyleBackColor = false;
            this.BtnAppend.Click += new System.EventHandler(this.button7_Click);
            // 
            // CmbOrder
            // 
            this.CmbOrder.FormattingEnabled = true;
            this.CmbOrder.Items.AddRange(new object[] {
            "Ascending",
            "Descending"});
            this.CmbOrder.Location = new System.Drawing.Point(653, 64);
            this.CmbOrder.Name = "CmbOrder";
            this.CmbOrder.Size = new System.Drawing.Size(121, 23);
            this.CmbOrder.TabIndex = 53;
            // 
            // CmbSField
            // 
            this.CmbSField.FormattingEnabled = true;
            this.CmbSField.Location = new System.Drawing.Point(481, 65);
            this.CmbSField.Name = "CmbSField";
            this.CmbSField.Size = new System.Drawing.Size(121, 23);
            this.CmbSField.TabIndex = 52;
            this.CmbSField.Click += new System.EventHandler(this.CmbSField_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(423, 69);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(51, 15);
            this.label2.TabIndex = 50;
            this.label2.Text = "Sort By :";
            // 
            // CmbTable
            // 
            this.CmbTable.Enabled = false;
            this.CmbTable.FormattingEnabled = true;
            this.CmbTable.Location = new System.Drawing.Point(144, 35);
            this.CmbTable.Name = "CmbTable";
            this.CmbTable.Size = new System.Drawing.Size(121, 23);
            this.CmbTable.TabIndex = 51;
            this.CmbTable.SelectedIndexChanged += new System.EventHandler(this.CmbTable_SelectedIndexChanged);
            this.CmbTable.Click += new System.EventHandler(this.CmbTable_Click);
            // 
            // rbtnOR
            // 
            this.rbtnOR.AutoSize = true;
            this.rbtnOR.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.rbtnOR.Location = new System.Drawing.Point(86, 10);
            this.rbtnOR.Name = "rbtnOR";
            this.rbtnOR.Size = new System.Drawing.Size(41, 19);
            this.rbtnOR.TabIndex = 50;
            this.rbtnOR.TabStop = true;
            this.rbtnOR.Text = "OR";
            this.rbtnOR.UseVisualStyleBackColor = true;
            // 
            // rbtnAND
            // 
            this.rbtnAND.AutoSize = true;
            this.rbtnAND.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.rbtnAND.Location = new System.Drawing.Point(35, 10);
            this.rbtnAND.Name = "rbtnAND";
            this.rbtnAND.Size = new System.Drawing.Size(48, 19);
            this.rbtnAND.TabIndex = 49;
            this.rbtnAND.TabStop = true;
            this.rbtnAND.Text = "AND";
            this.rbtnAND.UseVisualStyleBackColor = true;
            this.rbtnAND.CheckedChanged += new System.EventHandler(this.rbtnAND_CheckedChanged);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.groupBox3);
            this.groupBox2.Controls.Add(this.groupBox1);
            this.groupBox2.Location = new System.Drawing.Point(0, 0);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1270, 569);
            this.groupBox2.TabIndex = 50;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = "Auto Search";
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.FlexGrdCustEnquiry);
            this.groupBox3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox3.ForeColor = System.Drawing.Color.Red;
            this.groupBox3.Location = new System.Drawing.Point(6, 142);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(1130, 421);
            this.groupBox3.TabIndex = 57;
            this.groupBox3.TabStop = false;
            this.groupBox3.Text = "ItemDetails";
            // 
            // FlexGrdCustEnquiry
            // 
            this.FlexGrdCustEnquiry.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlexGrdCustEnquiry.ColumnInfo = resources.GetString("FlexGrdCustEnquiry.ColumnInfo");
            this.FlexGrdCustEnquiry.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexGrdCustEnquiry.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlexGrdCustEnquiry.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexGrdCustEnquiry.Location = new System.Drawing.Point(7, 17);
            this.FlexGrdCustEnquiry.Name = "FlexGrdCustEnquiry";
            this.FlexGrdCustEnquiry.Rows.Count = 2;
            this.FlexGrdCustEnquiry.Rows.DefaultSize = 20;
            this.FlexGrdCustEnquiry.Size = new System.Drawing.Size(1123, 398);
            this.FlexGrdCustEnquiry.StyleInfo = resources.GetString("FlexGrdCustEnquiry.StyleInfo");
            this.FlexGrdCustEnquiry.TabIndex = 8;
            this.FlexGrdCustEnquiry.Tag = "SSSNNOOOO";
            // 
            // CmbPageSize
            // 
            this.CmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPageSize.FormattingEnabled = true;
            this.CmbPageSize.Items.AddRange(new object[] {
            "10",
            "25",
            "50",
            "100"});
            this.CmbPageSize.Location = new System.Drawing.Point(945, 593);
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.Size = new System.Drawing.Size(48, 21);
            this.CmbPageSize.TabIndex = 6770;
            this.CmbPageSize.SelectedIndexChanged += new System.EventHandler(this.CmbPageSize_SelectedIndexChanged);
            // 
            // label19
            // 
            this.label19.AutoSize = true;
            this.label19.Location = new System.Drawing.Point(872, 597);
            this.label19.Name = "label19";
            this.label19.Size = new System.Drawing.Size(61, 13);
            this.label19.TabIndex = 6771;
            this.label19.Text = "Page Size :";
            // 
            // lblPageDesc
            // 
            this.lblPageDesc.AutoSize = true;
            this.lblPageDesc.Location = new System.Drawing.Point(153, 6);
            this.lblPageDesc.Name = "lblPageDesc";
            this.lblPageDesc.Size = new System.Drawing.Size(0, 13);
            this.lblPageDesc.TabIndex = 14;
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPageNo.Location = new System.Drawing.Point(122, 19);
            this.TxtPageNo.MaxLength = 4;
            this.TxtPageNo.Name = "TxtPageNo";
            this.TxtPageNo.Size = new System.Drawing.Size(46, 20);
            this.TxtPageNo.TabIndex = 13;
            this.TxtPageNo.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            this.TxtPageNo.TextChanged += new System.EventHandler(this.TxtPageNo_TextChanged);
            this.TxtPageNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPageNo_KeyPress);
            this.TxtPageNo.Validated += new System.EventHandler(this.TxtPageNo_Validated);
            // 
            // BtnGo
            // 
            this.BtnGo.Location = new System.Drawing.Point(239, 18);
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.Size = new System.Drawing.Size(37, 21);
            this.BtnGo.TabIndex = 14;
            this.BtnGo.Text = "Go";
            this.BtnGo.UseVisualStyleBackColor = true;
            this.BtnGo.Click += new System.EventHandler(this.BtnGo_Click);
            // 
            // BtnLast
            // 
            this.BtnLast.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLast.Location = new System.Drawing.Point(92, 18);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(25, 21);
            this.BtnLast.TabIndex = 12;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnNext
            // 
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.Location = new System.Drawing.Point(62, 18);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(25, 21);
            this.BtnNext.TabIndex = 11;
            this.BtnNext.Text = ">";
            this.BtnNext.UseVisualStyleBackColor = true;
            this.BtnNext.Click += new System.EventHandler(this.BtnNext_Click);
            // 
            // BtnFirst
            // 
            this.BtnFirst.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnFirst.Location = new System.Drawing.Point(32, 18);
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.Size = new System.Drawing.Size(25, 21);
            this.BtnFirst.TabIndex = 10;
            this.BtnFirst.Text = "<";
            this.BtnFirst.UseVisualStyleBackColor = true;
            this.BtnFirst.Click += new System.EventHandler(this.BtnFirst_Click);
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.Location = new System.Drawing.Point(5, 18);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(25, 21);
            this.BtnPrevious.TabIndex = 9;
            this.BtnPrevious.Text = "<<";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // Page
            // 
            this.Page.AutoSize = true;
            this.Page.Location = new System.Drawing.Point(174, 21);
            this.Page.Name = "Page";
            this.Page.Size = new System.Drawing.Size(9, 13);
            this.Page.TabIndex = 17;
            this.Page.Text = "l";
            // 
            // groupBox6
            // 
            this.groupBox6.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.groupBox6.Controls.Add(this.Page);
            this.groupBox6.Controls.Add(this.BtnPrevious);
            this.groupBox6.Controls.Add(this.BtnFirst);
            this.groupBox6.Controls.Add(this.BtnNext);
            this.groupBox6.Controls.Add(this.BtnLast);
            this.groupBox6.Controls.Add(this.BtnGo);
            this.groupBox6.Controls.Add(this.TxtPageNo);
            this.groupBox6.Controls.Add(this.lblPageDesc);
            this.groupBox6.Location = new System.Drawing.Point(0, 566);
            this.groupBox6.Name = "groupBox6";
            this.groupBox6.Size = new System.Drawing.Size(712, 53);
            this.groupBox6.TabIndex = 6769;
            this.groupBox6.TabStop = false;
            // 
            // RemitTxtQryVal
            // 
            this.RemitTxtQryVal.AutoCompleteMode = System.Windows.Forms.AutoCompleteMode.SuggestAppend;
            this.RemitTxtQryVal.AutoCompleteSource = System.Windows.Forms.AutoCompleteSource.CustomSource;
            this.RemitTxtQryVal.Location = new System.Drawing.Point(629, 34);
            this.RemitTxtQryVal.Name = "RemitTxtQryVal";
            this.RemitTxtQryVal.Size = new System.Drawing.Size(133, 23);
            this.RemitTxtQryVal.TabIndex = 67;
            this.RemitTxtQryVal.TextChanged += new System.EventHandler(this.RemitTxtQryVal_TextChanged_1);
            this.RemitTxtQryVal.Leave += new System.EventHandler(this.RemitTxtQryVal_Leave);
            // 
            // RemittxtBetween
            // 
            this.RemittxtBetween.BackColor = System.Drawing.Color.White;
            this.RemittxtBetween.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.RemittxtBetween.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.RemittxtBetween.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.RemittxtBetween.ForeColor = System.Drawing.SystemColors.WindowText;
            this.RemittxtBetween.Location = new System.Drawing.Point(770, 32);
            this.RemittxtBetween.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.RemittxtBetween.MaxLength = 25;
            this.RemittxtBetween.Multiline = true;
            this.RemittxtBetween.Name = "RemittxtBetween";
            this.RemittxtBetween.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.RemittxtBetween.Size = new System.Drawing.Size(131, 23);
            this.RemittxtBetween.TabIndex = 58;
            this.RemittxtBetween.Tag = "";
            // 
            // TxtAccName
            // 
            this.TxtAccName.BackColor = System.Drawing.Color.White;
            this.TxtAccName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtAccName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtAccName.Location = new System.Drawing.Point(992, 30);
            this.TxtAccName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtAccName.MaxLength = 25;
            this.TxtAccName.Multiline = true;
            this.TxtAccName.Name = "TxtAccName";
            this.TxtAccName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtAccName.Size = new System.Drawing.Size(131, 23);
            this.TxtAccName.TabIndex = 68;
            this.TxtAccName.Tag = "";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label3.Cursor = System.Windows.Forms.Cursors.Default;
            this.label3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Black;
            this.label3.Location = new System.Drawing.Point(901, 34);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label3.Size = new System.Drawing.Size(91, 15);
            this.label3.TabIndex = 69;
            this.label3.Text = "Account Name :";
            // 
            // ReportView
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1137, 626);
            this.Controls.Add(this.CmbPageSize);
            this.Controls.Add(this.label19);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox6);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "ReportView";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "ReportView";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.ReportView_FormClosing);
            this.Load += new System.EventHandler(this.ReportView_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlexGrdCustEnquiry)).EndInit();
            this.groupBox6.ResumeLayout(false);
            this.groupBox6.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.ComboBox CmbField;
        private System.Windows.Forms.ComboBox CmbCondition;
        private System.Windows.Forms.GroupBox groupBox1;
        public System.Windows.Forms.TextBox RemitTxtGenQry;
        private System.Windows.Forms.Button button3;
        private System.Windows.Forms.Button button4;
        private System.Windows.Forms.Button button5;
        private System.Windows.Forms.Button button6;
        private System.Windows.Forms.Button BtnAppend;
        private System.Windows.Forms.ComboBox CmbOrder;
        private System.Windows.Forms.ComboBox CmbSField;
        public System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox CmbTable;
        private System.Windows.Forms.RadioButton rbtnOR;
        private System.Windows.Forms.RadioButton rbtnAND;
        private System.Windows.Forms.GroupBox groupBox2;
        public System.Windows.Forms.TextBox RTxtHidGenQry;
        public System.Windows.Forms.TextBox RTxtHidGenQryMir;
        private System.Windows.Forms.GroupBox groupBox3;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexGrdCustEnquiry;
        private System.Windows.Forms.ComboBox RemitdrpDataType;
        private System.Windows.Forms.DateTimePicker DTP4;
        private System.Windows.Forms.DateTimePicker DTP3;
        private System.Windows.Forms.ComboBox CmbReport;
        private System.Windows.Forms.ComboBox CmbPageSize;
        private System.Windows.Forms.Label label19;
        private System.Windows.Forms.Label lblPageDesc;
        private System.Windows.Forms.TextBox TxtPageNo;
        private System.Windows.Forms.Button BtnGo;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Label Page;
        private System.Windows.Forms.GroupBox groupBox6;
        private System.Windows.Forms.Button button1;
        public System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox RemitTxtQryVal;
        public System.Windows.Forms.TextBox TxtAccName;
        public System.Windows.Forms.TextBox RemittxtBetween;
        public System.Windows.Forms.Label label3;
    }
}