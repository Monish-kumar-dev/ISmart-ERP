namespace SWOT_MFG
{
    partial class FrmRepNew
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmRepNew));
            this.OptBetweenDates = new System.Windows.Forms.RadioButton();
            this.OptParticular = new System.Windows.Forms.RadioButton();
            this.OptAll = new System.Windows.Forms.RadioButton();
            this.txtdtto = new System.Windows.Forms.TextBox();
            this.txtdtfrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.txtBased = new System.Windows.Forms.TextBox();
            this.lblBase = new System.Windows.Forms.Label();
            this.txtOption = new System.Windows.Forms.TextBox();
            this.lblOptionF1 = new System.Windows.Forms.Label();
            this.lblOption = new System.Windows.Forms.Label();
            this.DTPTo = new System.Windows.Forms.DateTimePicker();
            this.DTPFrom = new System.Windows.Forms.DateTimePicker();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnExit = new System.Windows.Forms.Button();
            this.btnChequePrint = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnPreview = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.cmbBxty = new System.Windows.Forms.ComboBox();
            this.lbltyear = new System.Windows.Forms.Label();
            this.cmbBxfy = new System.Windows.Forms.ComboBox();
            this.cmbBxToMnth = new System.Windows.Forms.ComboBox();
            this.lbltmnth = new System.Windows.Forms.Label();
            this.checkBox1 = new System.Windows.Forms.CheckBox();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.TxtPassWord = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.ChkInvoice = new System.Windows.Forms.CheckBox();
            this.CmbAccountYear = new System.Windows.Forms.ComboBox();
            this.LblAccountYear = new System.Windows.Forms.Label();
            this.GrpBRS = new System.Windows.Forms.GroupBox();
            this.RdInterest = new System.Windows.Forms.RadioButton();
            this.RdNotCleared = new System.Windows.Forms.RadioButton();
            this.RdCleared = new System.Windows.Forms.RadioButton();
            this.ChkEditedVoucher = new System.Windows.Forms.CheckBox();
            this.ChkCanceledVoucher = new System.Windows.Forms.CheckBox();
            this.ChkDeletedVoucher = new System.Windows.Forms.CheckBox();
            this.TxtWeekNo = new System.Windows.Forms.TextBox();
            this.ChkCumulative = new System.Windows.Forms.CheckBox();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.TxtBase2 = new System.Windows.Forms.TextBox();
            this.LblBase2 = new System.Windows.Forms.Label();
            this.LblRptType = new System.Windows.Forms.Label();
            this.CmbRptType = new System.Windows.Forms.ComboBox();
            this.Grp = new System.Windows.Forms.GroupBox();
            this.OptLedger = new System.Windows.Forms.RadioButton();
            this.OptSubGroup = new System.Windows.Forms.RadioButton();
            this.OptGroup = new System.Windows.Forms.RadioButton();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.GrpBRS.SuspendLayout();
            this.Grp.SuspendLayout();
            this.SuspendLayout();
            // 
            // OptBetweenDates
            // 
            this.OptBetweenDates.AutoSize = true;
            this.OptBetweenDates.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.OptBetweenDates.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.OptBetweenDates.Location = new System.Drawing.Point(394, 46);
            this.OptBetweenDates.Margin = new System.Windows.Forms.Padding(4);
            this.OptBetweenDates.Name = "OptBetweenDates";
            this.OptBetweenDates.Size = new System.Drawing.Size(120, 22);
            this.OptBetweenDates.TabIndex = 2;
            this.OptBetweenDates.TabStop = true;
            this.OptBetweenDates.Text = "Between Dates";
            this.OptBetweenDates.UseVisualStyleBackColor = true;
            this.OptBetweenDates.Visible = false;
            this.OptBetweenDates.CheckedChanged += new System.EventHandler(this.OptBetweenDates_CheckedChanged);
            this.OptBetweenDates.Click += new System.EventHandler(this.OptBetweenDates_Click);
            this.OptBetweenDates.Leave += new System.EventHandler(this.OptBetweenDates_Leave);
            // 
            // OptParticular
            // 
            this.OptParticular.AutoSize = true;
            this.OptParticular.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.OptParticular.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.OptParticular.Location = new System.Drawing.Point(229, 46);
            this.OptParticular.Margin = new System.Windows.Forms.Padding(4);
            this.OptParticular.Name = "OptParticular";
            this.OptParticular.Size = new System.Drawing.Size(84, 22);
            this.OptParticular.TabIndex = 1;
            this.OptParticular.TabStop = true;
            this.OptParticular.Text = "Particular";
            this.OptParticular.UseVisualStyleBackColor = true;
            this.OptParticular.CheckedChanged += new System.EventHandler(this.OptParticular_CheckedChanged);
            this.OptParticular.Click += new System.EventHandler(this.OptParticular_Click);
            // 
            // OptAll
            // 
            this.OptAll.AutoSize = true;
            this.OptAll.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.OptAll.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.OptAll.Location = new System.Drawing.Point(83, 46);
            this.OptAll.Margin = new System.Windows.Forms.Padding(4);
            this.OptAll.Name = "OptAll";
            this.OptAll.Size = new System.Drawing.Size(47, 22);
            this.OptAll.TabIndex = 0;
            this.OptAll.TabStop = true;
            this.OptAll.Text = "ALL";
            this.OptAll.UseVisualStyleBackColor = true;
            this.OptAll.CheckedChanged += new System.EventHandler(this.OptAll_CheckedChanged);
            // 
            // txtdtto
            // 
            this.txtdtto.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtdtto.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtdtto.Location = new System.Drawing.Point(421, 92);
            this.txtdtto.Margin = new System.Windows.Forms.Padding(4);
            this.txtdtto.MaxLength = 10;
            this.txtdtto.Name = "txtdtto";
            this.txtdtto.Size = new System.Drawing.Size(133, 26);
            this.txtdtto.TabIndex = 5;
            this.txtdtto.TextChanged += new System.EventHandler(this.txtdtto_TextChanged);
            this.txtdtto.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtdtto_KeyPress);
            this.txtdtto.Leave += new System.EventHandler(this.txtdtto_Leave);
            // 
            // txtdtfrom
            // 
            this.txtdtfrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtdtfrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtdtfrom.Location = new System.Drawing.Point(145, 92);
            this.txtdtfrom.Margin = new System.Windows.Forms.Padding(4);
            this.txtdtfrom.MaxLength = 10;
            this.txtdtfrom.Name = "txtdtfrom";
            this.txtdtfrom.Size = new System.Drawing.Size(133, 26);
            this.txtdtfrom.TabIndex = 3;
            this.txtdtfrom.TextChanged += new System.EventHandler(this.txtdtfrom_TextChanged);
            this.txtdtfrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtdtfrom_KeyPress);
            this.txtdtfrom.Leave += new System.EventHandler(this.txtdtfrom_Leave);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.LblTo.Location = new System.Drawing.Point(354, 95);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(38, 18);
            this.LblTo.TabIndex = 11;
            this.LblTo.Text = "To    :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.LblFrom.Location = new System.Drawing.Point(55, 95);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(56, 18);
            this.LblFrom.TabIndex = 10;
            this.LblFrom.Text = "From    :";
            // 
            // txtBased
            // 
            this.txtBased.BackColor = System.Drawing.SystemColors.Window;
            this.txtBased.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtBased.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtBased.Location = new System.Drawing.Point(229, 176);
            this.txtBased.Margin = new System.Windows.Forms.Padding(4);
            this.txtBased.Name = "txtBased";
            this.txtBased.Size = new System.Drawing.Size(200, 26);
            this.txtBased.TabIndex = 8;
            this.txtBased.DoubleClick += new System.EventHandler(this.txtBased_DoubleClick);
            this.txtBased.Enter += new System.EventHandler(this.txtBased_Enter);
            this.txtBased.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtBased_KeyDown);
            this.txtBased.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtBased_KeyPress);
            this.txtBased.Leave += new System.EventHandler(this.txtBased_Leave);
            // 
            // lblBase
            // 
            this.lblBase.AutoSize = true;
            this.lblBase.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblBase.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.lblBase.Location = new System.Drawing.Point(55, 180);
            this.lblBase.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblBase.Name = "lblBase";
            this.lblBase.Size = new System.Drawing.Size(55, 18);
            this.lblBase.TabIndex = 14;
            this.lblBase.Text = "Label2 :";
            // 
            // txtOption
            // 
            this.txtOption.BackColor = System.Drawing.SystemColors.Window;
            this.txtOption.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtOption.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtOption.Location = new System.Drawing.Point(229, 135);
            this.txtOption.Margin = new System.Windows.Forms.Padding(4);
            this.txtOption.Name = "txtOption";
            this.txtOption.Size = new System.Drawing.Size(200, 26);
            this.txtOption.TabIndex = 7;
            this.txtOption.TextChanged += new System.EventHandler(this.txtOption_TextChanged);
            this.txtOption.DoubleClick += new System.EventHandler(this.txtOption_DoubleClick);
            this.txtOption.Enter += new System.EventHandler(this.txtOption_Enter);
            this.txtOption.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtOption_KeyDown);
            this.txtOption.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtOption_KeyPress);
            this.txtOption.Leave += new System.EventHandler(this.txtOption_Leave);
            // 
            // lblOptionF1
            // 
            this.lblOptionF1.AutoSize = true;
            this.lblOptionF1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblOptionF1.ForeColor = System.Drawing.Color.Maroon;
            this.lblOptionF1.Location = new System.Drawing.Point(434, 139);
            this.lblOptionF1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblOptionF1.Name = "lblOptionF1";
            this.lblOptionF1.Size = new System.Drawing.Size(110, 18);
            this.lblOptionF1.TabIndex = 13;
            this.lblOptionF1.Text = "Press F1 for help";
            this.lblOptionF1.Visible = false;
            // 
            // lblOption
            // 
            this.lblOption.AutoSize = true;
            this.lblOption.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblOption.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.lblOption.Location = new System.Drawing.Point(55, 138);
            this.lblOption.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblOption.Name = "lblOption";
            this.lblOption.Size = new System.Drawing.Size(55, 18);
            this.lblOption.TabIndex = 12;
            this.lblOption.Text = "Label1 :";
            // 
            // DTPTo
            // 
            this.DTPTo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTPTo.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTPTo.Location = new System.Drawing.Point(549, 92);
            this.DTPTo.Margin = new System.Windows.Forms.Padding(4);
            this.DTPTo.Name = "DTPTo";
            this.DTPTo.Size = new System.Drawing.Size(23, 26);
            this.DTPTo.TabIndex = 6;
            this.DTPTo.ValueChanged += new System.EventHandler(this.DTPTo_ValueChanged);
            this.DTPTo.Validated += new System.EventHandler(this.DTPTo_Validated);
            // 
            // DTPFrom
            // 
            this.DTPFrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTPFrom.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTPFrom.Location = new System.Drawing.Point(273, 92);
            this.DTPFrom.Margin = new System.Windows.Forms.Padding(4);
            this.DTPFrom.Name = "DTPFrom";
            this.DTPFrom.Size = new System.Drawing.Size(21, 26);
            this.DTPFrom.TabIndex = 4;
            this.DTPFrom.ValueChanged += new System.EventHandler(this.DTPFrom_ValueChanged);
            this.DTPFrom.Validated += new System.EventHandler(this.DTPFrom_Validated);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.BtnExit);
            this.groupBox1.Controls.Add(this.btnChequePrint);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnPreview);
            this.groupBox1.Location = new System.Drawing.Point(14, 265);
            this.groupBox1.Margin = new System.Windows.Forms.Padding(4);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Padding = new System.Windows.Forms.Padding(4);
            this.groupBox1.Size = new System.Drawing.Size(723, 76);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // BtnExit
            // 
            this.BtnExit.BackColor = System.Drawing.Color.White;
            this.BtnExit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExit.BackgroundImage")));
            this.BtnExit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExit.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExit.ForeColor = System.Drawing.Color.White;
            this.BtnExit.Location = new System.Drawing.Point(322, 23);
            this.BtnExit.Name = "BtnExit";
            this.BtnExit.Size = new System.Drawing.Size(100, 34);
            this.BtnExit.TabIndex = 20;
            this.BtnExit.Text = "&Cancel";
            this.BtnExit.UseVisualStyleBackColor = false;
            this.BtnExit.Click += new System.EventHandler(this.BtnExit_Click);
            // 
            // btnChequePrint
            // 
            this.btnChequePrint.BackColor = System.Drawing.Color.White;
            this.btnChequePrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnChequePrint.BackgroundImage")));
            this.btnChequePrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnChequePrint.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnChequePrint.ForeColor = System.Drawing.Color.White;
            this.btnChequePrint.Location = new System.Drawing.Point(422, 23);
            this.btnChequePrint.Name = "btnChequePrint";
            this.btnChequePrint.Size = new System.Drawing.Size(100, 34);
            this.btnChequePrint.TabIndex = 20;
            this.btnChequePrint.Text = "C&heque Print";
            this.btnChequePrint.UseVisualStyleBackColor = false;
            this.btnChequePrint.Visible = false;
            this.btnChequePrint.Click += new System.EventHandler(this.btnChequePrint_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.Color.White;
            this.BtnPrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrint.BackgroundImage")));
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.White;
            this.BtnPrint.Location = new System.Drawing.Point(222, 23);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(100, 34);
            this.BtnPrint.TabIndex = 19;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnPreview
            // 
            this.BtnPreview.BackColor = System.Drawing.Color.White;
            this.BtnPreview.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPreview.BackgroundImage")));
            this.BtnPreview.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPreview.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPreview.ForeColor = System.Drawing.Color.White;
            this.BtnPreview.Location = new System.Drawing.Point(122, 23);
            this.BtnPreview.Name = "BtnPreview";
            this.BtnPreview.Size = new System.Drawing.Size(100, 34);
            this.BtnPreview.TabIndex = 18;
            this.BtnPreview.Text = "&Preview";
            this.BtnPreview.UseVisualStyleBackColor = false;
            this.BtnPreview.Click += new System.EventHandler(this.BtnPreview_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.cmbBxty);
            this.groupBox2.Controls.Add(this.lbltyear);
            this.groupBox2.Controls.Add(this.cmbBxfy);
            this.groupBox2.Controls.Add(this.cmbBxToMnth);
            this.groupBox2.Controls.Add(this.lbltmnth);
            this.groupBox2.Controls.Add(this.checkBox1);
            this.groupBox2.Controls.Add(this.groupBox3);
            this.groupBox2.Controls.Add(this.ChkInvoice);
            this.groupBox2.Controls.Add(this.CmbAccountYear);
            this.groupBox2.Controls.Add(this.LblAccountYear);
            this.groupBox2.Controls.Add(this.GrpBRS);
            this.groupBox2.Controls.Add(this.ChkEditedVoucher);
            this.groupBox2.Controls.Add(this.ChkCanceledVoucher);
            this.groupBox2.Controls.Add(this.ChkDeletedVoucher);
            this.groupBox2.Controls.Add(this.TxtWeekNo);
            this.groupBox2.Controls.Add(this.ChkCumulative);
            this.groupBox2.Controls.Add(this.TxtYear);
            this.groupBox2.Controls.Add(this.CmbMonth);
            this.groupBox2.Controls.Add(this.TxtBase2);
            this.groupBox2.Controls.Add(this.LblBase2);
            this.groupBox2.Controls.Add(this.DTPTo);
            this.groupBox2.Controls.Add(this.DTPFrom);
            this.groupBox2.Controls.Add(this.txtBased);
            this.groupBox2.Controls.Add(this.lblBase);
            this.groupBox2.Controls.Add(this.txtOption);
            this.groupBox2.Controls.Add(this.lblOptionF1);
            this.groupBox2.Controls.Add(this.lblOption);
            this.groupBox2.Controls.Add(this.txtdtto);
            this.groupBox2.Controls.Add(this.txtdtfrom);
            this.groupBox2.Controls.Add(this.LblTo);
            this.groupBox2.Controls.Add(this.OptBetweenDates);
            this.groupBox2.Controls.Add(this.OptParticular);
            this.groupBox2.Controls.Add(this.OptAll);
            this.groupBox2.Controls.Add(this.LblFrom);
            this.groupBox2.Controls.Add(this.LblRptType);
            this.groupBox2.Controls.Add(this.CmbRptType);
            this.groupBox2.Controls.Add(this.Grp);
            this.groupBox2.Location = new System.Drawing.Point(12, 1);
            this.groupBox2.Margin = new System.Windows.Forms.Padding(4);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Padding = new System.Windows.Forms.Padding(4);
            this.groupBox2.Size = new System.Drawing.Size(725, 264);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // cmbBxty
            // 
            this.cmbBxty.FormattingEnabled = true;
            this.cmbBxty.Location = new System.Drawing.Point(421, 115);
            this.cmbBxty.Name = "cmbBxty";
            this.cmbBxty.Size = new System.Drawing.Size(79, 26);
            this.cmbBxty.TabIndex = 228;
            // 
            // lbltyear
            // 
            this.lbltyear.AutoSize = true;
            this.lbltyear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbltyear.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.lbltyear.Location = new System.Drawing.Point(332, 116);
            this.lbltyear.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lbltyear.Name = "lbltyear";
            this.lbltyear.Size = new System.Drawing.Size(64, 18);
            this.lbltyear.TabIndex = 214;
            this.lbltyear.Text = "To   Year :";
            // 
            // cmbBxfy
            // 
            this.cmbBxfy.FormattingEnabled = true;
            this.cmbBxfy.Location = new System.Drawing.Point(606, 83);
            this.cmbBxfy.Name = "cmbBxfy";
            this.cmbBxfy.Size = new System.Drawing.Size(79, 26);
            this.cmbBxfy.TabIndex = 227;
            // 
            // cmbBxToMnth
            // 
            this.cmbBxToMnth.FormattingEnabled = true;
            this.cmbBxToMnth.Items.AddRange(new object[] {
            "Jan",
            "Feb",
            "Mar",
            "Apr",
            "May",
            "Jun",
            "Jul",
            "Aug",
            "Sep",
            "Oct",
            "Nov",
            "Dec"});
            this.cmbBxToMnth.Location = new System.Drawing.Point(145, 119);
            this.cmbBxToMnth.Name = "cmbBxToMnth";
            this.cmbBxToMnth.Size = new System.Drawing.Size(79, 26);
            this.cmbBxToMnth.TabIndex = 214;
            // 
            // lbltmnth
            // 
            this.lbltmnth.AutoSize = true;
            this.lbltmnth.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbltmnth.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.lbltmnth.Location = new System.Drawing.Point(56, 121);
            this.lbltmnth.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lbltmnth.Name = "lbltmnth";
            this.lbltmnth.Size = new System.Drawing.Size(76, 18);
            this.lbltmnth.TabIndex = 226;
            this.lbltmnth.Text = "To Month  :";
            // 
            // checkBox1
            // 
            this.checkBox1.AutoSize = true;
            this.checkBox1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.checkBox1.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.checkBox1.Location = new System.Drawing.Point(532, 63);
            this.checkBox1.Name = "checkBox1";
            this.checkBox1.Size = new System.Drawing.Size(73, 22);
            this.checkBox1.TabIndex = 225;
            this.checkBox1.Text = "Weekly";
            this.checkBox1.UseVisualStyleBackColor = true;
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.TxtPassWord);
            this.groupBox3.Controls.Add(this.label1);
            this.groupBox3.Location = new System.Drawing.Point(460, 205);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(264, 57);
            this.groupBox3.TabIndex = 224;
            this.groupBox3.TabStop = false;
            // 
            // TxtPassWord
            // 
            this.TxtPassWord.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPassWord.Location = new System.Drawing.Point(158, 20);
            this.TxtPassWord.Name = "TxtPassWord";
            this.TxtPassWord.Size = new System.Drawing.Size(100, 26);
            this.TxtPassWord.TabIndex = 6;
            this.TxtPassWord.Leave += new System.EventHandler(this.TxtPassWord_Leave);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(6, 22);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(138, 18);
            this.label1.TabIndex = 5;
            this.label1.Text = "Signature PassWord :";
            // 
            // ChkInvoice
            // 
            this.ChkInvoice.AutoSize = true;
            this.ChkInvoice.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkInvoice.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.ChkInvoice.Location = new System.Drawing.Point(503, 175);
            this.ChkInvoice.Name = "ChkInvoice";
            this.ChkInvoice.Size = new System.Drawing.Size(72, 22);
            this.ChkInvoice.TabIndex = 223;
            this.ChkInvoice.Text = "Invoice";
            this.ChkInvoice.UseVisualStyleBackColor = true;
            this.ChkInvoice.Visible = false;
            this.ChkInvoice.CheckedChanged += new System.EventHandler(this.ChkInvoice_CheckedChanged);
            // 
            // CmbAccountYear
            // 
            this.CmbAccountYear.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbAccountYear.FormattingEnabled = true;
            this.CmbAccountYear.Location = new System.Drawing.Point(424, 18);
            this.CmbAccountYear.Name = "CmbAccountYear";
            this.CmbAccountYear.Size = new System.Drawing.Size(173, 26);
            this.CmbAccountYear.TabIndex = 222;
            this.CmbAccountYear.Visible = false;
            this.CmbAccountYear.SelectedIndexChanged += new System.EventHandler(this.CmbAccountYear_SelectedIndexChanged);
            this.CmbAccountYear.Enter += new System.EventHandler(this.CmbAccountYear_Enter);
            // 
            // LblAccountYear
            // 
            this.LblAccountYear.AutoSize = true;
            this.LblAccountYear.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.LblAccountYear.Location = new System.Drawing.Point(306, 19);
            this.LblAccountYear.Name = "LblAccountYear";
            this.LblAccountYear.Size = new System.Drawing.Size(90, 18);
            this.LblAccountYear.TabIndex = 221;
            this.LblAccountYear.Text = "Report Type :";
            this.LblAccountYear.Visible = false;
            // 
            // GrpBRS
            // 
            this.GrpBRS.Controls.Add(this.RdInterest);
            this.GrpBRS.Controls.Add(this.RdNotCleared);
            this.GrpBRS.Controls.Add(this.RdCleared);
            this.GrpBRS.Location = new System.Drawing.Point(606, 100);
            this.GrpBRS.Name = "GrpBRS";
            this.GrpBRS.Size = new System.Drawing.Size(104, 103);
            this.GrpBRS.TabIndex = 217;
            this.GrpBRS.TabStop = false;
            this.GrpBRS.Visible = false;
            // 
            // RdInterest
            // 
            this.RdInterest.AutoSize = true;
            this.RdInterest.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.RdInterest.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.RdInterest.Location = new System.Drawing.Point(6, 75);
            this.RdInterest.Margin = new System.Windows.Forms.Padding(4);
            this.RdInterest.Name = "RdInterest";
            this.RdInterest.Size = new System.Drawing.Size(75, 22);
            this.RdInterest.TabIndex = 3;
            this.RdInterest.TabStop = true;
            this.RdInterest.Text = "Interest";
            this.RdInterest.UseVisualStyleBackColor = true;
            this.RdInterest.CheckedChanged += new System.EventHandler(this.RdInterest_CheckedChanged);
            // 
            // RdNotCleared
            // 
            this.RdNotCleared.AutoSize = true;
            this.RdNotCleared.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.RdNotCleared.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.RdNotCleared.Location = new System.Drawing.Point(5, 45);
            this.RdNotCleared.Margin = new System.Windows.Forms.Padding(4);
            this.RdNotCleared.Name = "RdNotCleared";
            this.RdNotCleared.Size = new System.Drawing.Size(100, 22);
            this.RdNotCleared.TabIndex = 2;
            this.RdNotCleared.TabStop = true;
            this.RdNotCleared.Text = "Not Cleared";
            this.RdNotCleared.UseVisualStyleBackColor = true;
            this.RdNotCleared.CheckedChanged += new System.EventHandler(this.RdNotCleared_CheckedChanged);
            // 
            // RdCleared
            // 
            this.RdCleared.AutoSize = true;
            this.RdCleared.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.RdCleared.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.RdCleared.Location = new System.Drawing.Point(6, 16);
            this.RdCleared.Margin = new System.Windows.Forms.Padding(4);
            this.RdCleared.Name = "RdCleared";
            this.RdCleared.Size = new System.Drawing.Size(74, 22);
            this.RdCleared.TabIndex = 1;
            this.RdCleared.TabStop = true;
            this.RdCleared.Text = "Cleared";
            this.RdCleared.UseVisualStyleBackColor = true;
            this.RdCleared.CheckedChanged += new System.EventHandler(this.RdCleared_CheckedChanged);
            // 
            // ChkEditedVoucher
            // 
            this.ChkEditedVoucher.AutoSize = true;
            this.ChkEditedVoucher.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkEditedVoucher.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.ChkEditedVoucher.Location = new System.Drawing.Point(220, 15);
            this.ChkEditedVoucher.Name = "ChkEditedVoucher";
            this.ChkEditedVoucher.Size = new System.Drawing.Size(121, 22);
            this.ChkEditedVoucher.TabIndex = 216;
            this.ChkEditedVoucher.Text = "Edited Voucher";
            this.ChkEditedVoucher.UseVisualStyleBackColor = true;
            this.ChkEditedVoucher.Visible = false;
            this.ChkEditedVoucher.CheckedChanged += new System.EventHandler(this.ChkEditedVoucher_CheckedChanged);
            // 
            // ChkCanceledVoucher
            // 
            this.ChkCanceledVoucher.AutoSize = true;
            this.ChkCanceledVoucher.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkCanceledVoucher.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.ChkCanceledVoucher.Location = new System.Drawing.Point(391, 17);
            this.ChkCanceledVoucher.Name = "ChkCanceledVoucher";
            this.ChkCanceledVoucher.Size = new System.Drawing.Size(138, 22);
            this.ChkCanceledVoucher.TabIndex = 215;
            this.ChkCanceledVoucher.Text = "Canceled Voucher";
            this.ChkCanceledVoucher.UseVisualStyleBackColor = true;
            this.ChkCanceledVoucher.Visible = false;
            this.ChkCanceledVoucher.CheckedChanged += new System.EventHandler(this.ChkCanceledVoucher_CheckedChanged);
            // 
            // ChkDeletedVoucher
            // 
            this.ChkDeletedVoucher.AutoSize = true;
            this.ChkDeletedVoucher.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkDeletedVoucher.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.ChkDeletedVoucher.Location = new System.Drawing.Point(83, 17);
            this.ChkDeletedVoucher.Name = "ChkDeletedVoucher";
            this.ChkDeletedVoucher.Size = new System.Drawing.Size(131, 22);
            this.ChkDeletedVoucher.TabIndex = 214;
            this.ChkDeletedVoucher.Text = "Deleted Voucher";
            this.ChkDeletedVoucher.UseVisualStyleBackColor = true;
            this.ChkDeletedVoucher.Visible = false;
            this.ChkDeletedVoucher.CheckedChanged += new System.EventHandler(this.ChkDeletedVoucher_CheckedChanged);
            // 
            // TxtWeekNo
            // 
            this.TxtWeekNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtWeekNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtWeekNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtWeekNo.Location = new System.Drawing.Point(145, 91);
            this.TxtWeekNo.MaxLength = 2;
            this.TxtWeekNo.Name = "TxtWeekNo";
            this.TxtWeekNo.Size = new System.Drawing.Size(75, 26);
            this.TxtWeekNo.TabIndex = 213;
            this.TxtWeekNo.Visible = false;
            this.TxtWeekNo.TextChanged += new System.EventHandler(this.TxtWeekNo_TextChanged);
            this.TxtWeekNo.DoubleClick += new System.EventHandler(this.TxtWeekNo_DoubleClick);
            this.TxtWeekNo.Enter += new System.EventHandler(this.TxtWeekNo_Enter);
            this.TxtWeekNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtWeekNo_KeyDown);
            this.TxtWeekNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtWeekNo_KeyPress);
            this.TxtWeekNo.Leave += new System.EventHandler(this.TxtWeekNo_Leave);
            // 
            // ChkCumulative
            // 
            this.ChkCumulative.AutoSize = true;
            this.ChkCumulative.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkCumulative.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.ChkCumulative.Location = new System.Drawing.Point(415, 68);
            this.ChkCumulative.Name = "ChkCumulative";
            this.ChkCumulative.Size = new System.Drawing.Size(99, 22);
            this.ChkCumulative.TabIndex = 212;
            this.ChkCumulative.Text = "Cumucative";
            this.ChkCumulative.UseVisualStyleBackColor = true;
            this.ChkCumulative.Visible = false;
            this.ChkCumulative.CheckedChanged += new System.EventHandler(this.ChkCumulative_CheckedChanged);
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(421, 92);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(75, 26);
            this.TxtYear.TabIndex = 211;
            this.TxtYear.Visible = false;
            this.TxtYear.TextChanged += new System.EventHandler(this.TxtYear_TextChanged);
            this.TxtYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtYear_KeyPress);
            // 
            // CmbMonth
            // 
            this.CmbMonth.BackColor = System.Drawing.SystemColors.Window;
            this.CmbMonth.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbMonth.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbMonth.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbMonth.Items.AddRange(new object[] {
            "Jan",
            "Feb",
            "Mar",
            "Apr",
            "May",
            "Jun",
            "Jul",
            "Aug",
            "Sep",
            "Oct",
            "Nov",
            "Dec"});
            this.CmbMonth.Location = new System.Drawing.Point(145, 91);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbMonth.Size = new System.Drawing.Size(90, 26);
            this.CmbMonth.TabIndex = 210;
            this.CmbMonth.Tag = "S";
            this.CmbMonth.Visible = false;
            this.CmbMonth.SelectedIndexChanged += new System.EventHandler(this.CmbMonth_SelectedIndexChanged);
            this.CmbMonth.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbMonth_KeyDown);
            this.CmbMonth.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbMonth_KeyPress);
            // 
            // TxtBase2
            // 
            this.TxtBase2.BackColor = System.Drawing.SystemColors.Window;
            this.TxtBase2.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtBase2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBase2.Location = new System.Drawing.Point(229, 218);
            this.TxtBase2.Margin = new System.Windows.Forms.Padding(4);
            this.TxtBase2.Name = "TxtBase2";
            this.TxtBase2.Size = new System.Drawing.Size(200, 26);
            this.TxtBase2.TabIndex = 9;
            this.TxtBase2.Visible = false;
            this.TxtBase2.DoubleClick += new System.EventHandler(this.TxtBase2_DoubleClick);
            this.TxtBase2.Enter += new System.EventHandler(this.TxtBase2_Enter);
            this.TxtBase2.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtBase2_KeyDown);
            this.TxtBase2.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtBase2_KeyPress);
            this.TxtBase2.Leave += new System.EventHandler(this.TxtBase2_Leave);
            // 
            // LblBase2
            // 
            this.LblBase2.AutoSize = true;
            this.LblBase2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblBase2.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.LblBase2.Location = new System.Drawing.Point(55, 221);
            this.LblBase2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblBase2.Name = "LblBase2";
            this.LblBase2.Size = new System.Drawing.Size(55, 18);
            this.LblBase2.TabIndex = 15;
            this.LblBase2.Text = "Label3 :";
            this.LblBase2.Visible = false;
            // 
            // LblRptType
            // 
            this.LblRptType.AutoSize = true;
            this.LblRptType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRptType.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.LblRptType.Location = new System.Drawing.Point(56, 21);
            this.LblRptType.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblRptType.Name = "LblRptType";
            this.LblRptType.Size = new System.Drawing.Size(52, 18);
            this.LblRptType.TabIndex = 220;
            this.LblRptType.Text = "Label4:";
            this.LblRptType.Visible = false;
            // 
            // CmbRptType
            // 
            this.CmbRptType.FormattingEnabled = true;
            this.CmbRptType.Items.AddRange(new object[] {
            "Attendance Register",
            "Punch Report",
            "Employee Attendance"});
            this.CmbRptType.Location = new System.Drawing.Point(230, 17);
            this.CmbRptType.Name = "CmbRptType";
            this.CmbRptType.Size = new System.Drawing.Size(182, 26);
            this.CmbRptType.TabIndex = 219;
            this.CmbRptType.Visible = false;
            // 
            // Grp
            // 
            this.Grp.Controls.Add(this.OptLedger);
            this.Grp.Controls.Add(this.OptSubGroup);
            this.Grp.Controls.Add(this.OptGroup);
            this.Grp.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Grp.Location = new System.Drawing.Point(108, 133);
            this.Grp.Margin = new System.Windows.Forms.Padding(4);
            this.Grp.Name = "Grp";
            this.Grp.Padding = new System.Windows.Forms.Padding(4);
            this.Grp.Size = new System.Drawing.Size(388, 65);
            this.Grp.TabIndex = 1;
            this.Grp.TabStop = false;
            this.Grp.Visible = false;
            // 
            // OptLedger
            // 
            this.OptLedger.AutoSize = true;
            this.OptLedger.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.OptLedger.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.OptLedger.Location = new System.Drawing.Point(267, 26);
            this.OptLedger.Margin = new System.Windows.Forms.Padding(4);
            this.OptLedger.Name = "OptLedger";
            this.OptLedger.Size = new System.Drawing.Size(71, 20);
            this.OptLedger.TabIndex = 213;
            this.OptLedger.TabStop = true;
            this.OptLedger.Text = "Ledger";
            this.OptLedger.UseVisualStyleBackColor = true;
            // 
            // OptSubGroup
            // 
            this.OptSubGroup.AutoSize = true;
            this.OptSubGroup.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.OptSubGroup.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.OptSubGroup.Location = new System.Drawing.Point(128, 26);
            this.OptSubGroup.Margin = new System.Windows.Forms.Padding(4);
            this.OptSubGroup.Name = "OptSubGroup";
            this.OptSubGroup.Size = new System.Drawing.Size(90, 20);
            this.OptSubGroup.TabIndex = 213;
            this.OptSubGroup.TabStop = true;
            this.OptSubGroup.Text = "SubGroup";
            this.OptSubGroup.UseVisualStyleBackColor = true;
            // 
            // OptGroup
            // 
            this.OptGroup.AutoSize = true;
            this.OptGroup.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.OptGroup.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.OptGroup.Location = new System.Drawing.Point(37, 26);
            this.OptGroup.Margin = new System.Windows.Forms.Padding(4);
            this.OptGroup.Name = "OptGroup";
            this.OptGroup.Size = new System.Drawing.Size(65, 20);
            this.OptGroup.TabIndex = 213;
            this.OptGroup.TabStop = true;
            this.OptGroup.Text = "Group";
            this.OptGroup.UseVisualStyleBackColor = true;
            // 
            // FrmRepNew
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(743, 343);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.groupBox2);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmRepNew";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Reports";
            this.Activated += new System.EventHandler(this.FrmReport_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmReport_FormClosing);
            this.Load += new System.EventHandler(this.FrmReport_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmReport_KeyPress);
            this.groupBox1.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.GrpBRS.ResumeLayout(false);
            this.GrpBRS.PerformLayout();
            this.Grp.ResumeLayout(false);
            this.Grp.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal System.Windows.Forms.RadioButton OptBetweenDates;
        internal System.Windows.Forms.RadioButton OptParticular;
        internal System.Windows.Forms.RadioButton OptAll;
        internal System.Windows.Forms.TextBox txtdtto;
        internal System.Windows.Forms.TextBox txtdtfrom;
        internal System.Windows.Forms.Label LblTo;
        internal System.Windows.Forms.Label LblFrom;
        internal System.Windows.Forms.TextBox txtBased;
        internal System.Windows.Forms.Label lblBase;
        internal System.Windows.Forms.TextBox txtOption;
        internal System.Windows.Forms.Label lblOptionF1;
        internal System.Windows.Forms.Label lblOption;
        internal System.Windows.Forms.DateTimePicker DTPTo;
        internal System.Windows.Forms.DateTimePicker DTPFrom;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        internal System.Windows.Forms.TextBox TxtBase2;
        internal System.Windows.Forms.Label LblBase2;
        internal System.Windows.Forms.TextBox TxtYear;
        public System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Button BtnExit;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnPreview;
        private System.Windows.Forms.GroupBox Grp;
        internal System.Windows.Forms.RadioButton OptLedger;
        internal System.Windows.Forms.RadioButton OptSubGroup;
        internal System.Windows.Forms.RadioButton OptGroup;
        internal System.Windows.Forms.TextBox TxtWeekNo;
        private System.Windows.Forms.Button btnChequePrint;
        private System.Windows.Forms.CheckBox ChkCanceledVoucher;
        private System.Windows.Forms.CheckBox ChkDeletedVoucher;
        private System.Windows.Forms.CheckBox ChkEditedVoucher;
        private System.Windows.Forms.GroupBox GrpBRS;
        internal System.Windows.Forms.RadioButton RdInterest;
        internal System.Windows.Forms.RadioButton RdNotCleared;
        internal System.Windows.Forms.RadioButton RdCleared;
        internal System.Windows.Forms.Label LblRptType;
        private System.Windows.Forms.ComboBox CmbRptType;
        private System.Windows.Forms.ComboBox CmbAccountYear;
        private System.Windows.Forms.Label LblAccountYear;
        private System.Windows.Forms.CheckBox ChkInvoice;
        private System.Windows.Forms.CheckBox ChkCumulative;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.TextBox TxtPassWord;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.CheckBox checkBox1;
        private System.Windows.Forms.ComboBox cmbBxty;
        internal System.Windows.Forms.Label lbltyear;
        private System.Windows.Forms.ComboBox cmbBxfy;
        private System.Windows.Forms.ComboBox cmbBxToMnth;
        internal System.Windows.Forms.Label lbltmnth;
    }
}