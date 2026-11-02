namespace SWOT_MFG
{
    partial class FrmCompanyProfile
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCompanyProfile));
            this.TabControl = new System.Windows.Forms.TabControl();
            this.Add1 = new System.Windows.Forms.TabPage();
            this.groupBox5 = new System.Windows.Forms.GroupBox();
            this.Btnsubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.TxtMail = new System.Windows.Forms.TextBox();
            this.TxtAdd = new System.Windows.Forms.TextBox();
            this.TxtFax = new System.Windows.Forms.TextBox();
            this.TxtState = new System.Windows.Forms.TextBox();
            this.TxtPhn = new System.Windows.Forms.TextBox();
            this.TxtPincode = new System.Windows.Forms.TextBox();
            this.TxtCountry = new System.Windows.Forms.TextBox();
            this.TxtCustCompany = new System.Windows.Forms.TextBox();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.TxtCity = new System.Windows.Forms.TextBox();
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
            this.GridRelease = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Edit = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxGrdBatchNo = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.LblEditF1 = new System.Windows.Forms.Label();
            this.TxtCust1 = new System.Windows.Forms.TextBox();
            this.label12 = new System.Windows.Forms.Label();
            this.buttonShow = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TabControl.SuspendLayout();
            this.Add1.SuspendLayout();
            this.groupBox5.SuspendLayout();
            this.groupBox4.SuspendLayout();
            this.groupBox3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridRelease)).BeginInit();
            this.Edit.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatchNo)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // TabControl
            // 
            this.TabControl.Controls.Add(this.Add1);
            this.TabControl.Controls.Add(this.Edit);
            this.TabControl.Dock = System.Windows.Forms.DockStyle.Fill;
            this.TabControl.Location = new System.Drawing.Point(0, 0);
            this.TabControl.Name = "TabControl";
            this.TabControl.SelectedIndex = 0;
            this.TabControl.Size = new System.Drawing.Size(808, 486);
            this.TabControl.TabIndex = 0;
            this.TabControl.SelectedIndexChanged += new System.EventHandler(this.TabControl_SelectedIndexChanged);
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
            this.Add1.Size = new System.Drawing.Size(800, 460);
            this.Add1.TabIndex = 0;
            this.Add1.Text = "Add";
            this.Add1.Click += new System.EventHandler(this.tabPage1_Click);
            // 
            // groupBox5
            // 
            this.groupBox5.Controls.Add(this.Btnsubmit);
            this.groupBox5.Controls.Add(this.BtnCancel);
            this.groupBox5.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.groupBox5.Location = new System.Drawing.Point(3, 407);
            this.groupBox5.Name = "groupBox5";
            this.groupBox5.Size = new System.Drawing.Size(794, 50);
            this.groupBox5.TabIndex = 7;
            this.groupBox5.TabStop = false;
            // 
            // Btnsubmit
            // 
            this.Btnsubmit.BackColor = System.Drawing.Color.White;
            this.Btnsubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnsubmit.BackgroundImage")));
            this.Btnsubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnsubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnsubmit.ForeColor = System.Drawing.Color.White;
            this.Btnsubmit.Location = new System.Drawing.Point(277, 12);
            this.Btnsubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Btnsubmit.Name = "Btnsubmit";
            this.Btnsubmit.Size = new System.Drawing.Size(100, 34);
            this.Btnsubmit.TabIndex = 5;
            this.Btnsubmit.Text = "&Submit";
            this.Btnsubmit.UseVisualStyleBackColor = false;
            this.Btnsubmit.Click += new System.EventHandler(this.Btnsubmit_Click_1);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(383, 11);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 6;
            this.BtnCancel.Text = "Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click_1);
            // 
            // groupBox4
            // 
            this.groupBox4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox4.Controls.Add(this.TxtMail);
            this.groupBox4.Controls.Add(this.TxtAdd);
            this.groupBox4.Controls.Add(this.TxtFax);
            this.groupBox4.Controls.Add(this.TxtState);
            this.groupBox4.Controls.Add(this.TxtPhn);
            this.groupBox4.Controls.Add(this.TxtPincode);
            this.groupBox4.Controls.Add(this.TxtCountry);
            this.groupBox4.Controls.Add(this.TxtCustCompany);
            this.groupBox4.Controls.Add(this.TxtCustCode);
            this.groupBox4.Controls.Add(this.label10);
            this.groupBox4.Controls.Add(this.TxtCity);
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
            this.groupBox4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox4.Location = new System.Drawing.Point(3, 3);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(794, 144);
            this.groupBox4.TabIndex = 2;
            this.groupBox4.TabStop = false;
            // 
            // TxtMail
            // 
            this.TxtMail.Location = new System.Drawing.Point(438, 121);
            this.TxtMail.Name = "TxtMail";
            this.TxtMail.Size = new System.Drawing.Size(157, 22);
            this.TxtMail.TabIndex = 19;
            // 
            // TxtAdd
            // 
            this.TxtAdd.Location = new System.Drawing.Point(437, 47);
            this.TxtAdd.Name = "TxtAdd";
            this.TxtAdd.Size = new System.Drawing.Size(157, 22);
            this.TxtAdd.TabIndex = 18;
            // 
            // TxtFax
            // 
            this.TxtFax.Location = new System.Drawing.Point(438, 96);
            this.TxtFax.Name = "TxtFax";
            this.TxtFax.Size = new System.Drawing.Size(157, 22);
            this.TxtFax.TabIndex = 17;
            // 
            // TxtState
            // 
            this.TxtState.Location = new System.Drawing.Point(109, 94);
            this.TxtState.Name = "TxtState";
            this.TxtState.Size = new System.Drawing.Size(155, 22);
            this.TxtState.TabIndex = 16;
            // 
            // TxtPhn
            // 
            this.TxtPhn.Location = new System.Drawing.Point(438, 71);
            this.TxtPhn.Name = "TxtPhn";
            this.TxtPhn.Size = new System.Drawing.Size(157, 22);
            this.TxtPhn.TabIndex = 15;
            // 
            // TxtPincode
            // 
            this.TxtPincode.Location = new System.Drawing.Point(437, 21);
            this.TxtPincode.Name = "TxtPincode";
            this.TxtPincode.Size = new System.Drawing.Size(157, 22);
            this.TxtPincode.TabIndex = 14;
            // 
            // TxtCountry
            // 
            this.TxtCountry.Location = new System.Drawing.Point(108, 118);
            this.TxtCountry.Name = "TxtCountry";
            this.TxtCountry.Size = new System.Drawing.Size(156, 22);
            this.TxtCountry.TabIndex = 13;
            // 
            // TxtCustCompany
            // 
            this.TxtCustCompany.Location = new System.Drawing.Point(109, 43);
            this.TxtCustCompany.Name = "TxtCustCompany";
            this.TxtCustCompany.Size = new System.Drawing.Size(154, 22);
            this.TxtCustCompany.TabIndex = 12;
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.Location = new System.Drawing.Point(109, 18);
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.Size = new System.Drawing.Size(154, 22);
            this.TxtCustCode.TabIndex = 11;
            this.TxtCustCode.TextChanged += new System.EventHandler(this.TxtCustCode_TextChanged);
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(392, 118);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(45, 15);
            this.label10.TabIndex = 10;
            this.label10.Text = "Email :";
            // 
            // TxtCity
            // 
            this.TxtCity.Location = new System.Drawing.Point(109, 68);
            this.TxtCity.Name = "TxtCity";
            this.TxtCity.Size = new System.Drawing.Size(154, 22);
            this.TxtCity.TabIndex = 9;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(404, 95);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(33, 15);
            this.label9.TabIndex = 8;
            this.label9.Text = "Fax :";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(388, 72);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(49, 15);
            this.label8.TabIndex = 7;
            this.label8.Text = "Phone :";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(380, 48);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(57, 15);
            this.label7.TabIndex = 6;
            this.label7.Text = "Address :";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(378, 24);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(60, 15);
            this.label6.TabIndex = 5;
            this.label6.Text = "PinCode :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(56, 119);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(54, 15);
            this.label5.TabIndex = 4;
            this.label5.Text = "Country :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(69, 94);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(41, 15);
            this.label4.TabIndex = 3;
            this.label4.Text = "State :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(78, 69);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(32, 15);
            this.label3.TabIndex = 2;
            this.label3.Text = "City :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(8, 44);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(102, 15);
            this.label2.TabIndex = 1;
            this.label2.Text = "Company Name :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(13, 19);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(97, 15);
            this.label1.TabIndex = 0;
            this.label1.Text = "Company Code :";
            this.label1.Click += new System.EventHandler(this.label1_Click);
            // 
            // groupBox3
            // 
            this.groupBox3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox3.Controls.Add(this.GridRelease);
            this.groupBox3.Location = new System.Drawing.Point(3, 147);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(794, 243);
            this.groupBox3.TabIndex = 1;
            this.groupBox3.TabStop = false;
            // 
            // GridRelease
            // 
            this.GridRelease.BackColor = System.Drawing.Color.White;
            this.GridRelease.ColumnInfo = resources.GetString("GridRelease.ColumnInfo");
            this.GridRelease.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridRelease.Location = new System.Drawing.Point(6, 13);
            this.GridRelease.Name = "GridRelease";
            this.GridRelease.Rows.Count = 2;
            this.GridRelease.Rows.DefaultSize = 20;
            this.GridRelease.Size = new System.Drawing.Size(779, 241);
            this.GridRelease.StyleInfo = resources.GetString("GridRelease.StyleInfo");
            this.GridRelease.TabIndex = 52;
            this.GridRelease.Click += new System.EventHandler(this.GridRelease_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.groupBox2);
            this.Edit.Controls.Add(this.groupBox1);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(800, 460);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.FlxGrdBatchNo);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.groupBox2.Location = new System.Drawing.Point(3, 113);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(794, 344);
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
            this.FlxGrdBatchNo.Location = new System.Drawing.Point(6, 19);
            this.FlxGrdBatchNo.Name = "FlxGrdBatchNo";
            this.FlxGrdBatchNo.Rows.Count = 2;
            this.FlxGrdBatchNo.Rows.DefaultSize = 20;
            this.FlxGrdBatchNo.Size = new System.Drawing.Size(782, 310);
            this.FlxGrdBatchNo.StyleInfo = resources.GetString("FlxGrdBatchNo.StyleInfo");
            this.FlxGrdBatchNo.TabIndex = 10;
            this.FlxGrdBatchNo.Tag = "";
            this.FlxGrdBatchNo.Click += new System.EventHandler(this.FlxGrdBatchNo_Click);
            this.FlxGrdBatchNo.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxGrdBatchNo_MouseClick);
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.LblEditF1);
            this.groupBox1.Controls.Add(this.TxtCust1);
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.buttonShow);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(794, 84);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // LblEditF1
            // 
            this.LblEditF1.AutoSize = true;
            this.LblEditF1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEditF1.ForeColor = System.Drawing.Color.Blue;
            this.LblEditF1.Location = new System.Drawing.Point(274, 34);
            this.LblEditF1.Name = "LblEditF1";
            this.LblEditF1.Size = new System.Drawing.Size(105, 15);
            this.LblEditF1.TabIndex = 13;
            this.LblEditF1.Text = "Press F1 For Help";
            this.LblEditF1.Visible = false;
            // 
            // TxtCust1
            // 
            this.TxtCust1.Location = new System.Drawing.Point(119, 31);
            this.TxtCust1.Name = "TxtCust1";
            this.TxtCust1.Size = new System.Drawing.Size(154, 20);
            this.TxtCust1.TabIndex = 12;
            this.TxtCust1.TextChanged += new System.EventHandler(this.TxtCust1_TextChanged);
            this.TxtCust1.DoubleClick += new System.EventHandler(this.TxtCust1_DoubleClick);
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.Location = new System.Drawing.Point(22, 33);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(94, 15);
            this.label12.TabIndex = 5;
            this.label12.Text = "CompanyCode :";
            // 
            // buttonShow
            // 
            this.buttonShow.BackColor = System.Drawing.Color.White;
            this.buttonShow.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("buttonShow.BackgroundImage")));
            this.buttonShow.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.buttonShow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.buttonShow.ForeColor = System.Drawing.Color.White;
            this.buttonShow.Location = new System.Drawing.Point(646, 24);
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
            this.BtnProcess.Location = new System.Drawing.Point(517, 24);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 3;
            this.BtnProcess.Text = "Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Contact Person";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.Width = 200;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Designation";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.Width = 200;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "Email ";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.Width = 200;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Contact Number";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.Width = 200;
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.HeaderText = "Extension NO";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.Width = 150;
            // 
            // FrmCompanyProfile
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(808, 486);
            this.Controls.Add(this.TabControl);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCompanyProfile";
            this.Tag = "Company Profile";
            this.Text = "Company Profile";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCompanyProfile_FormClosing);
            this.Load += new System.EventHandler(this.FrmCompanyProfile_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmCompanyProfile_KeyPress);
            this.TabControl.ResumeLayout(false);
            this.Add1.ResumeLayout(false);
            this.groupBox5.ResumeLayout(false);
            this.groupBox4.ResumeLayout(false);
            this.groupBox4.PerformLayout();
            this.groupBox3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GridRelease)).EndInit();
            this.Edit.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatchNo)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TabControl;
        private System.Windows.Forms.TabPage Add1;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button buttonShow;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TextBox TxtCust1;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Label LblEditF1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.GroupBox groupBox4;
        private System.Windows.Forms.TextBox TxtMail;
        private System.Windows.Forms.TextBox TxtAdd;
        private System.Windows.Forms.TextBox TxtFax;
        private System.Windows.Forms.TextBox TxtState;
        private System.Windows.Forms.TextBox TxtPhn;
        private System.Windows.Forms.TextBox TxtPincode;
        private System.Windows.Forms.TextBox TxtCountry;
        private System.Windows.Forms.TextBox TxtCustCompany;
        private System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.TextBox TxtCity;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private C1.Win.C1FlexGrid.C1FlexGrid GridRelease;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button Btnsubmit;
        private System.Windows.Forms.GroupBox groupBox5;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdBatchNo;
    }
}