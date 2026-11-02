namespace SWOT_MFG
{
    partial class FrmHundiGrnEntry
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmHundiGrnEntry));
            this.TblCtrl = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.button3 = new System.Windows.Forms.Button();
            this.label11 = new System.Windows.Forms.Label();
            this.txtfileuploadDt = new System.Windows.Forms.TextBox();
            this.BtnDtdownload = new System.Windows.Forms.Button();
            this.BtnDtupload = new System.Windows.Forms.Button();
            this.BtnDtBrowse = new System.Windows.Forms.Button();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.label10 = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.LblDate = new System.Windows.Forms.Label();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.Btnprocess = new System.Windows.Forms.Button();
            this.TxtAcccyr = new System.Windows.Forms.TextBox();
            this.lblmantory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Btn1Cancel = new System.Windows.Forms.Button();
            this.LblInsRow = new System.Windows.Forms.Label();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.lbls2 = new System.Windows.Forms.Label();
            this.GrdHun = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.DtpSI = new System.Windows.Forms.DateTimePicker();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtHunSINo = new System.Windows.Forms.TextBox();
            this.lblrange = new System.Windows.Forms.Label();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.GrdCaliEntryRpt = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdSHun = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.lblEdit = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtSSIno = new System.Windows.Forms.TextBox();
            this.ASNUpload = new System.Windows.Forms.TabPage();
            this.picEncodedBarCode = new System.Windows.Forms.PictureBox();
            this.BtnBrowse = new System.Windows.Forms.Button();
            this.TxtFilePath = new System.Windows.Forms.TextBox();
            this.label26 = new System.Windows.Forms.Label();
            this.label25 = new System.Windows.Forms.Label();
            this.BtnSaveAsn = new System.Windows.Forms.Button();
            this.BtnCancelAsn = new System.Windows.Forms.Button();
            this.c1FlexGrid1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label13 = new System.Windows.Forms.Label();
            this.label14 = new System.Windows.Forms.Label();
            this.label15 = new System.Windows.Forms.Label();
            this.dateTimePicker3 = new System.Windows.Forms.DateTimePicker();
            this.todate = new System.Windows.Forms.TextBox();
            this.dateTimePicker4 = new System.Windows.Forms.DateTimePicker();
            this.fromdate = new System.Windows.Forms.TextBox();
            this.BtnProcessASN = new System.Windows.Forms.Button();
            this.label16 = new System.Windows.Forms.Label();
            this.label17 = new System.Windows.Forms.Label();
            this.TxtCustName1 = new System.Windows.Forms.TextBox();
            this.label19 = new System.Windows.Forms.Label();
            this.label20 = new System.Windows.Forms.Label();
            this.label21 = new System.Windows.Forms.Label();
            this.Txtcustcode1 = new System.Windows.Forms.TextBox();
            this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();
            this.TblCtrl.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdHun)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCaliEntryRpt)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSHun)).BeginInit();
            this.ASNUpload.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.picEncodedBarCode)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).BeginInit();
            this.SuspendLayout();
            // 
            // TblCtrl
            // 
            this.TblCtrl.Controls.Add(this.Add);
            this.TblCtrl.Controls.Add(this.Edit);
            this.TblCtrl.Controls.Add(this.ASNUpload);
            this.TblCtrl.Location = new System.Drawing.Point(2, -3);
            this.TblCtrl.Name = "TblCtrl";
            this.TblCtrl.SelectedIndex = 0;
            this.TblCtrl.Size = new System.Drawing.Size(1108, 450);
            this.TblCtrl.TabIndex = 0;
            this.TblCtrl.SelectedIndexChanged += new System.EventHandler(this.TblCtrl_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.button3);
            this.Add.Controls.Add(this.label11);
            this.Add.Controls.Add(this.txtfileuploadDt);
            this.Add.Controls.Add(this.BtnDtdownload);
            this.Add.Controls.Add(this.BtnDtupload);
            this.Add.Controls.Add(this.BtnDtBrowse);
            this.Add.Controls.Add(this.TxtLocName);
            this.Add.Controls.Add(this.label9);
            this.Add.Controls.Add(this.label10);
            this.Add.Controls.Add(this.label12);
            this.Add.Controls.Add(this.TxtLocCode);
            this.Add.Controls.Add(this.label8);
            this.Add.Controls.Add(this.label7);
            this.Add.Controls.Add(this.LblDate);
            this.Add.Controls.Add(this.dateTimePicker2);
            this.Add.Controls.Add(this.TxtTo);
            this.Add.Controls.Add(this.dateTimePicker1);
            this.Add.Controls.Add(this.TxtFrom);
            this.Add.Controls.Add(this.Btnprocess);
            this.Add.Controls.Add(this.TxtAcccyr);
            this.Add.Controls.Add(this.lblmantory);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.Btn1Cancel);
            this.Add.Controls.Add(this.LblInsRow);
            this.Add.Controls.Add(this.LblDelRow);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Controls.Add(this.LblHelp);
            this.Add.Controls.Add(this.lbls2);
            this.Add.Controls.Add(this.GrdHun);
            this.Add.Controls.Add(this.DtpSI);
            this.Add.Controls.Add(this.TxtCustName);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.TxtHunSINo);
            this.Add.Controls.Add(this.lblrange);
            this.Add.Controls.Add(this.TxtCustCode);
            this.Add.Controls.Add(this.GrdCaliEntryRpt);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1100, 424);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // button3
            // 
            this.button3.BackColor = System.Drawing.Color.White;
            this.button3.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button3.BackgroundImage")));
            this.button3.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button3.ForeColor = System.Drawing.Color.White;
            this.button3.Location = new System.Drawing.Point(962, 5);
            this.button3.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(86, 30);
            this.button3.TabIndex = 466;
            this.button3.Text = "Process";
            this.button3.UseVisualStyleBackColor = false;
            this.button3.Visible = false;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Location = new System.Drawing.Point(752, 47);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(66, 13);
            this.label11.TabIndex = 465;
            this.label11.Text = "Upload File :";
            // 
            // txtfileuploadDt
            // 
            this.txtfileuploadDt.BackColor = System.Drawing.Color.White;
            this.txtfileuploadDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtfileuploadDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtfileuploadDt.Location = new System.Drawing.Point(828, 44);
            this.txtfileuploadDt.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.txtfileuploadDt.MaxLength = 50;
            this.txtfileuploadDt.Name = "txtfileuploadDt";
            this.txtfileuploadDt.ReadOnly = true;
            this.txtfileuploadDt.Size = new System.Drawing.Size(163, 21);
            this.txtfileuploadDt.TabIndex = 464;
            this.txtfileuploadDt.Tag = "";
            // 
            // BtnDtdownload
            // 
            this.BtnDtdownload.BackColor = System.Drawing.Color.White;
            this.BtnDtdownload.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnDtdownload.BackgroundImage")));
            this.BtnDtdownload.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnDtdownload.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnDtdownload.ForeColor = System.Drawing.Color.White;
            this.BtnDtdownload.Location = new System.Drawing.Point(872, 5);
            this.BtnDtdownload.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnDtdownload.Name = "BtnDtdownload";
            this.BtnDtdownload.Size = new System.Drawing.Size(86, 30);
            this.BtnDtdownload.TabIndex = 463;
            this.BtnDtdownload.Text = "&Download";
            this.BtnDtdownload.UseVisualStyleBackColor = false;
            this.BtnDtdownload.Click += new System.EventHandler(this.BtnDtdownload_Click);
            // 
            // BtnDtupload
            // 
            this.BtnDtupload.BackColor = System.Drawing.Color.White;
            this.BtnDtupload.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnDtupload.BackgroundImage")));
            this.BtnDtupload.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnDtupload.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnDtupload.ForeColor = System.Drawing.Color.White;
            this.BtnDtupload.Location = new System.Drawing.Point(793, 5);
            this.BtnDtupload.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnDtupload.Name = "BtnDtupload";
            this.BtnDtupload.Size = new System.Drawing.Size(75, 30);
            this.BtnDtupload.TabIndex = 462;
            this.BtnDtupload.Text = "&Upload";
            this.BtnDtupload.UseVisualStyleBackColor = false;
            this.BtnDtupload.Click += new System.EventHandler(this.BtnDtupload_Click_1);
            // 
            // BtnDtBrowse
            // 
            this.BtnDtBrowse.BackColor = System.Drawing.Color.White;
            this.BtnDtBrowse.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnDtBrowse.BackgroundImage")));
            this.BtnDtBrowse.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnDtBrowse.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnDtBrowse.ForeColor = System.Drawing.Color.White;
            this.BtnDtBrowse.Location = new System.Drawing.Point(715, 5);
            this.BtnDtBrowse.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnDtBrowse.Name = "BtnDtBrowse";
            this.BtnDtBrowse.Size = new System.Drawing.Size(75, 30);
            this.BtnDtBrowse.TabIndex = 461;
            this.BtnDtBrowse.Text = "&Browse..";
            this.BtnDtBrowse.UseVisualStyleBackColor = false;
            this.BtnDtBrowse.Click += new System.EventHandler(this.BtnDtBrowse_Click_1);
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.White;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocName.Location = new System.Drawing.Point(252, 20);
            this.TxtLocName.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.TxtLocName.MaxLength = 50;
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.Size = new System.Drawing.Size(253, 21);
            this.TxtLocName.TabIndex = 460;
            this.TxtLocName.Tag = "";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Blue;
            this.label9.Location = new System.Drawing.Point(517, 21);
            this.label9.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(56, 15);
            this.label9.TabIndex = 459;
            this.label9.Text = "Press F1 ";
            this.label9.Visible = false;
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.Blue;
            this.label10.Location = new System.Drawing.Point(503, 22);
            this.label10.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(13, 15);
            this.label10.TabIndex = 458;
            this.label10.Text = "*";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.Location = new System.Drawing.Point(57, 20);
            this.label12.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(92, 15);
            this.label12.TabIndex = 456;
            this.label12.Text = "Location Code :";
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.Color.White;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.Location = new System.Drawing.Point(155, 20);
            this.TxtLocCode.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.TxtLocCode.MaxLength = 50;
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.Size = new System.Drawing.Size(182, 21);
            this.TxtLocCode.TabIndex = 1;
            this.TxtLocCode.Tag = "S Location Code";
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(715, 75);
            this.label8.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(13, 15);
            this.label8.TabIndex = 454;
            this.label8.Text = "*";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(270, 74);
            this.label7.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(13, 15);
            this.label7.TabIndex = 453;
            this.label7.Text = "*";
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(734, 73);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(77, 15);
            this.LblDate.TabIndex = 452;
            this.LblDate.Text = "(dd/mm/yyyy)";
            this.LblDate.Visible = false;
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(688, 71);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(19, 20);
            this.dateTimePicker2.TabIndex = 451;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(599, 71);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(108, 21);
            this.TxtTo.TabIndex = 450;
            this.TxtTo.Tag = "";
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(243, 72);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(19, 20);
            this.dateTimePicker1.TabIndex = 449;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(154, 72);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(108, 21);
            this.TxtFrom.TabIndex = 448;
            this.TxtFrom.Tag = "";
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            // 
            // Btnprocess
            // 
            this.Btnprocess.BackColor = System.Drawing.Color.White;
            this.Btnprocess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnprocess.BackgroundImage")));
            this.Btnprocess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnprocess.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnprocess.ForeColor = System.Drawing.Color.White;
            this.Btnprocess.Location = new System.Drawing.Point(776, 93);
            this.Btnprocess.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.Btnprocess.Name = "Btnprocess";
            this.Btnprocess.Size = new System.Drawing.Size(90, 32);
            this.Btnprocess.TabIndex = 447;
            this.Btnprocess.Text = "&Process";
            this.Btnprocess.UseVisualStyleBackColor = false;
            this.Btnprocess.Click += new System.EventHandler(this.Btnprocess_Click);
            // 
            // TxtAcccyr
            // 
            this.TxtAcccyr.BackColor = System.Drawing.Color.White;
            this.TxtAcccyr.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAcccyr.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAcccyr.Location = new System.Drawing.Point(252, 46);
            this.TxtAcccyr.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAcccyr.Name = "TxtAcccyr";
            this.TxtAcccyr.Size = new System.Drawing.Size(107, 21);
            this.TxtAcccyr.TabIndex = 445;
            this.TxtAcccyr.Tag = "";
            // 
            // lblmantory
            // 
            this.lblmantory.AutoSize = true;
            this.lblmantory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblmantory.ForeColor = System.Drawing.Color.Blue;
            this.lblmantory.Location = new System.Drawing.Point(565, 392);
            this.lblmantory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblmantory.Name = "lblmantory";
            this.lblmantory.Size = new System.Drawing.Size(109, 15);
            this.lblmantory.TabIndex = 444;
            this.lblmantory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(361, 384);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(90, 32);
            this.BtnSubmit.TabIndex = 442;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // Btn1Cancel
            // 
            this.Btn1Cancel.BackColor = System.Drawing.Color.White;
            this.Btn1Cancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btn1Cancel.BackgroundImage")));
            this.Btn1Cancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btn1Cancel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btn1Cancel.ForeColor = System.Drawing.Color.White;
            this.Btn1Cancel.Location = new System.Drawing.Point(451, 383);
            this.Btn1Cancel.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.Btn1Cancel.Name = "Btn1Cancel";
            this.Btn1Cancel.Size = new System.Drawing.Size(90, 32);
            this.Btn1Cancel.TabIndex = 443;
            this.Btn1Cancel.Text = "&Cancel";
            this.Btn1Cancel.UseVisualStyleBackColor = false;
            this.Btn1Cancel.Click += new System.EventHandler(this.Btn1Cancel_Click);
            // 
            // LblInsRow
            // 
            this.LblInsRow.AutoSize = true;
            this.LblInsRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsRow.Location = new System.Drawing.Point(575, 127);
            this.LblInsRow.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblInsRow.Name = "LblInsRow";
            this.LblInsRow.Size = new System.Drawing.Size(129, 15);
            this.LblInsRow.TabIndex = 441;
            this.LblInsRow.Text = "Press F3 To Insert Row";
            this.LblInsRow.Visible = false;
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(274, 127);
            this.LblDelRow.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(131, 15);
            this.LblDelRow.TabIndex = 440;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            this.LblDelRow.Visible = false;
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(94, 127);
            this.LblHelp1.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(53, 15);
            this.LblHelp1.TabIndex = 439;
            this.LblHelp1.Text = "Press F1";
            this.LblHelp1.Visible = false;
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(361, 99);
            this.LblHelp.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(56, 15);
            this.LblHelp.TabIndex = 438;
            this.LblHelp.Text = "Press F1 ";
            this.LblHelp.Visible = false;
            // 
            // lbls2
            // 
            this.lbls2.AutoSize = true;
            this.lbls2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls2.ForeColor = System.Drawing.Color.Blue;
            this.lbls2.Location = new System.Drawing.Point(345, 99);
            this.lbls2.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.lbls2.Name = "lbls2";
            this.lbls2.Size = new System.Drawing.Size(13, 15);
            this.lbls2.TabIndex = 437;
            this.lbls2.Text = "*";
            // 
            // GrdHun
            // 
            this.GrdHun.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdHun.ColumnInfo = resources.GetString("GrdHun.ColumnInfo");
            this.GrdHun.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdHun.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.GrdHun.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdHun.Location = new System.Drawing.Point(6, 144);
            this.GrdHun.Name = "GrdHun";
            this.GrdHun.Rows.Count = 2;
            this.GrdHun.Rows.DefaultSize = 20;
            this.GrdHun.Size = new System.Drawing.Size(1088, 234);
            this.GrdHun.StyleInfo = resources.GetString("GrdHun.StyleInfo");
            this.GrdHun.TabIndex = 436;
            this.GrdHun.Tag = "SSSSSOSSSSSOOO";
            this.GrdHun.LeaveCell += new System.EventHandler(this.GrdHun_LeaveCell);
            this.GrdHun.Click += new System.EventHandler(this.GrdHun_Click);
            this.GrdHun.DoubleClick += new System.EventHandler(this.GrdHun_DoubleClick);
            this.GrdHun.Enter += new System.EventHandler(this.GrdHun_Enter);
            this.GrdHun.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdHun_KeyDown);
            this.GrdHun.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdHun_KeyPress);
            this.GrdHun.Validating += new System.ComponentModel.CancelEventHandler(this.GrdHun_Validating);
            this.GrdHun.Validated += new System.EventHandler(this.GrdHun_Validated_1);
            // 
            // DtpSI
            // 
            this.DtpSI.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DtpSI.Location = new System.Drawing.Point(598, 46);
            this.DtpSI.Name = "DtpSI";
            this.DtpSI.Size = new System.Drawing.Size(107, 20);
            this.DtpSI.TabIndex = 434;
            this.DtpSI.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.DtpSI_KeyPress);
            // 
            // TxtCustName
            // 
            this.TxtCustName.BackColor = System.Drawing.Color.White;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustName.Location = new System.Drawing.Point(597, 99);
            this.TxtCustName.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.TxtCustName.MaxLength = 50;
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.Size = new System.Drawing.Size(154, 21);
            this.TxtCustName.TabIndex = 432;
            this.TxtCustName.Tag = "S Range";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(490, 101);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(103, 15);
            this.label5.TabIndex = 431;
            this.label5.Text = "Customer Name :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(567, 73);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(27, 15);
            this.label3.TabIndex = 430;
            this.label3.Text = "To :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(541, 48);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(53, 15);
            this.label1.TabIndex = 429;
            this.label1.Text = "SI Date :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(34, 71);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(113, 15);
            this.label4.TabIndex = 428;
            this.label4.Text = "Cutt Off Date From :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(104, 46);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(43, 15);
            this.label2.TabIndex = 427;
            this.label2.Text = "SI No :";
            // 
            // TxtHunSINo
            // 
            this.TxtHunSINo.BackColor = System.Drawing.Color.White;
            this.TxtHunSINo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtHunSINo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtHunSINo.Location = new System.Drawing.Point(155, 46);
            this.TxtHunSINo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtHunSINo.Name = "TxtHunSINo";
            this.TxtHunSINo.Size = new System.Drawing.Size(107, 21);
            this.TxtHunSINo.TabIndex = 426;
            this.TxtHunSINo.Tag = "";
            // 
            // lblrange
            // 
            this.lblrange.AutoSize = true;
            this.lblrange.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrange.Location = new System.Drawing.Point(48, 99);
            this.lblrange.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblrange.Name = "lblrange";
            this.lblrange.Size = new System.Drawing.Size(98, 15);
            this.lblrange.TabIndex = 425;
            this.lblrange.Text = "Customer Code :";
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.BackColor = System.Drawing.Color.White;
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustCode.Location = new System.Drawing.Point(154, 99);
            this.TxtCustCode.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.TxtCustCode.MaxLength = 50;
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.Size = new System.Drawing.Size(182, 21);
            this.TxtCustCode.TabIndex = 2;
            this.TxtCustCode.Tag = "S Customer Code";
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.TxtCustCode_DoubleClick);
            this.TxtCustCode.Enter += new System.EventHandler(this.TxtCustCode_Enter);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustCode_KeyPress);
            this.TxtCustCode.Leave += new System.EventHandler(this.TxtCustCode_Leave);
            // 
            // GrdCaliEntryRpt
            // 
            this.GrdCaliEntryRpt.ColumnInfo = resources.GetString("GrdCaliEntryRpt.ColumnInfo");
            this.GrdCaliEntryRpt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdCaliEntryRpt.Location = new System.Drawing.Point(220, 203);
            this.GrdCaliEntryRpt.Name = "GrdCaliEntryRpt";
            this.GrdCaliEntryRpt.Rows.DefaultSize = 20;
            this.GrdCaliEntryRpt.Size = new System.Drawing.Size(852, 151);
            this.GrdCaliEntryRpt.StyleInfo = resources.GetString("GrdCaliEntryRpt.StyleInfo");
            this.GrdCaliEntryRpt.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdCaliEntryRpt.TabIndex = 6701;
            this.GrdCaliEntryRpt.Tag = "";
            this.GrdCaliEntryRpt.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.System;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.GrdSHun);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.lblEdit);
            this.Edit.Controls.Add(this.label6);
            this.Edit.Controls.Add(this.TxtSSIno);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1100, 424);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // GrdSHun
            // 
            this.GrdSHun.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdSHun.AutoGenerateColumns = false;
            this.GrdSHun.ColumnInfo = resources.GetString("GrdSHun.ColumnInfo");
            this.GrdSHun.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdSHun.Location = new System.Drawing.Point(157, 69);
            this.GrdSHun.Name = "GrdSHun";
            this.GrdSHun.Rows.Count = 2;
            this.GrdSHun.Rows.DefaultSize = 20;
            this.GrdSHun.Size = new System.Drawing.Size(775, 337);
            this.GrdSHun.TabIndex = 448;
            this.GrdSHun.TabStop = false;
            this.GrdSHun.Click += new System.EventHandler(this.GrdSHun_Click);
            this.GrdSHun.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdSHun_MouseClick);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(790, 18);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(79, 26);
            this.BtnShowAll.TabIndex = 446;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // lblEdit
            // 
            this.lblEdit.AutoSize = true;
            this.lblEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lblEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblEdit.ForeColor = System.Drawing.Color.Blue;
            this.lblEdit.Location = new System.Drawing.Point(490, 26);
            this.lblEdit.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblEdit.Name = "lblEdit";
            this.lblEdit.Size = new System.Drawing.Size(105, 15);
            this.lblEdit.TabIndex = 430;
            this.lblEdit.Text = "Press F1 For Help";
            this.lblEdit.Visible = false;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(193, 25);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(43, 15);
            this.label6.TabIndex = 429;
            this.label6.Text = "SI No :";
            // 
            // TxtSSIno
            // 
            this.TxtSSIno.BackColor = System.Drawing.Color.White;
            this.TxtSSIno.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSSIno.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSSIno.Location = new System.Drawing.Point(241, 23);
            this.TxtSSIno.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSSIno.Name = "TxtSSIno";
            this.TxtSSIno.Size = new System.Drawing.Size(242, 21);
            this.TxtSSIno.TabIndex = 428;
            this.TxtSSIno.Tag = "";
            this.TxtSSIno.TextChanged += new System.EventHandler(this.TxtSSIno_TextChanged);
            this.TxtSSIno.DoubleClick += new System.EventHandler(this.TxtSSIno_DoubleClick);
            this.TxtSSIno.Enter += new System.EventHandler(this.TxtSSIno_Enter);
            this.TxtSSIno.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSSIno_KeyDown);
            this.TxtSSIno.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSSIno_KeyPress);
            this.TxtSSIno.Leave += new System.EventHandler(this.TxtSSIno_Leave);
            // 
            // ASNUpload
            // 
            this.ASNUpload.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ASNUpload.Controls.Add(this.picEncodedBarCode);
            this.ASNUpload.Controls.Add(this.BtnBrowse);
            this.ASNUpload.Controls.Add(this.TxtFilePath);
            this.ASNUpload.Controls.Add(this.label26);
            this.ASNUpload.Controls.Add(this.label25);
            this.ASNUpload.Controls.Add(this.BtnSaveAsn);
            this.ASNUpload.Controls.Add(this.BtnCancelAsn);
            this.ASNUpload.Controls.Add(this.c1FlexGrid1);
            this.ASNUpload.Controls.Add(this.label13);
            this.ASNUpload.Controls.Add(this.label14);
            this.ASNUpload.Controls.Add(this.label15);
            this.ASNUpload.Controls.Add(this.dateTimePicker3);
            this.ASNUpload.Controls.Add(this.todate);
            this.ASNUpload.Controls.Add(this.dateTimePicker4);
            this.ASNUpload.Controls.Add(this.fromdate);
            this.ASNUpload.Controls.Add(this.BtnProcessASN);
            this.ASNUpload.Controls.Add(this.label16);
            this.ASNUpload.Controls.Add(this.label17);
            this.ASNUpload.Controls.Add(this.TxtCustName1);
            this.ASNUpload.Controls.Add(this.label19);
            this.ASNUpload.Controls.Add(this.label20);
            this.ASNUpload.Controls.Add(this.label21);
            this.ASNUpload.Controls.Add(this.Txtcustcode1);
            this.ASNUpload.Location = new System.Drawing.Point(4, 22);
            this.ASNUpload.Name = "ASNUpload";
            this.ASNUpload.Padding = new System.Windows.Forms.Padding(3);
            this.ASNUpload.Size = new System.Drawing.Size(1100, 424);
            this.ASNUpload.TabIndex = 2;
            this.ASNUpload.Text = "ASN UpLoad";
            // 
            // picEncodedBarCode
            // 
            this.picEncodedBarCode.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.picEncodedBarCode.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            this.picEncodedBarCode.Location = new System.Drawing.Point(150, 375);
            this.picEncodedBarCode.Name = "picEncodedBarCode";
            this.picEncodedBarCode.Size = new System.Drawing.Size(222, 51);
            this.picEncodedBarCode.SizeMode = System.Windows.Forms.PictureBoxSizeMode.StretchImage;
            this.picEncodedBarCode.TabIndex = 19710;
            this.picEncodedBarCode.TabStop = false;
            this.picEncodedBarCode.Visible = false;
            // 
            // BtnBrowse
            // 
            this.BtnBrowse.BackColor = System.Drawing.Color.White;
            this.BtnBrowse.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnBrowse.BackgroundImage")));
            this.BtnBrowse.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnBrowse.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnBrowse.ForeColor = System.Drawing.Color.White;
            this.BtnBrowse.Location = new System.Drawing.Point(1019, 31);
            this.BtnBrowse.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnBrowse.Name = "BtnBrowse";
            this.BtnBrowse.Size = new System.Drawing.Size(75, 30);
            this.BtnBrowse.TabIndex = 19709;
            this.BtnBrowse.Text = "&Upload";
            this.BtnBrowse.UseVisualStyleBackColor = false;
            this.BtnBrowse.Click += new System.EventHandler(this.BtnBrowse_Click);
            // 
            // TxtFilePath
            // 
            this.TxtFilePath.AcceptsReturn = true;
            this.TxtFilePath.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFilePath.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFilePath.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtFilePath.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFilePath.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtFilePath.Location = new System.Drawing.Point(801, 37);
            this.TxtFilePath.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFilePath.MaxLength = 50;
            this.TxtFilePath.Name = "TxtFilePath";
            this.TxtFilePath.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtFilePath.Size = new System.Drawing.Size(197, 21);
            this.TxtFilePath.TabIndex = 19707;
            // 
            // label26
            // 
            this.label26.AutoSize = true;
            this.label26.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label26.Cursor = System.Windows.Forms.Cursors.Default;
            this.label26.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label26.ForeColor = System.Drawing.Color.Black;
            this.label26.Location = new System.Drawing.Point(733, 39);
            this.label26.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label26.Name = "label26";
            this.label26.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label26.Size = new System.Drawing.Size(61, 15);
            this.label26.TabIndex = 19708;
            this.label26.Text = "File Path :";
            // 
            // label25
            // 
            this.label25.AutoSize = true;
            this.label25.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label25.ForeColor = System.Drawing.Color.Blue;
            this.label25.Location = new System.Drawing.Point(615, 395);
            this.label25.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label25.Name = "label25";
            this.label25.Size = new System.Drawing.Size(109, 15);
            this.label25.TabIndex = 479;
            this.label25.Text = "* Mandatory Fields";
            // 
            // BtnSaveAsn
            // 
            this.BtnSaveAsn.BackColor = System.Drawing.Color.White;
            this.BtnSaveAsn.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSaveAsn.BackgroundImage")));
            this.BtnSaveAsn.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSaveAsn.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSaveAsn.ForeColor = System.Drawing.Color.White;
            this.BtnSaveAsn.Location = new System.Drawing.Point(411, 387);
            this.BtnSaveAsn.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnSaveAsn.Name = "BtnSaveAsn";
            this.BtnSaveAsn.Size = new System.Drawing.Size(90, 32);
            this.BtnSaveAsn.TabIndex = 477;
            this.BtnSaveAsn.Text = "&Submit";
            this.BtnSaveAsn.UseVisualStyleBackColor = false;
            this.BtnSaveAsn.Click += new System.EventHandler(this.BtnSaveAsn_Click);
            // 
            // BtnCancelAsn
            // 
            this.BtnCancelAsn.BackColor = System.Drawing.Color.White;
            this.BtnCancelAsn.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancelAsn.BackgroundImage")));
            this.BtnCancelAsn.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancelAsn.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancelAsn.ForeColor = System.Drawing.Color.White;
            this.BtnCancelAsn.Location = new System.Drawing.Point(501, 386);
            this.BtnCancelAsn.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnCancelAsn.Name = "BtnCancelAsn";
            this.BtnCancelAsn.Size = new System.Drawing.Size(90, 32);
            this.BtnCancelAsn.TabIndex = 478;
            this.BtnCancelAsn.Text = "&Cancel";
            this.BtnCancelAsn.UseVisualStyleBackColor = false;
            this.BtnCancelAsn.Click += new System.EventHandler(this.BtnCancelAsn_Click);
            // 
            // c1FlexGrid1
            // 
            this.c1FlexGrid1.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.c1FlexGrid1.ColumnInfo = resources.GetString("c1FlexGrid1.ColumnInfo");
            this.c1FlexGrid1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.c1FlexGrid1.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.c1FlexGrid1.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.c1FlexGrid1.Location = new System.Drawing.Point(9, 111);
            this.c1FlexGrid1.Name = "c1FlexGrid1";
            this.c1FlexGrid1.Rows.Count = 2;
            this.c1FlexGrid1.Rows.DefaultSize = 20;
            this.c1FlexGrid1.Size = new System.Drawing.Size(1088, 264);
            this.c1FlexGrid1.StyleInfo = resources.GetString("c1FlexGrid1.StyleInfo");
            this.c1FlexGrid1.TabIndex = 476;
            this.c1FlexGrid1.Tag = "SSSSOOOOOOOOOO";
            this.c1FlexGrid1.Click += new System.EventHandler(this.c1FlexGrid1_Click);
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.ForeColor = System.Drawing.Color.Blue;
            this.label13.Location = new System.Drawing.Point(582, 52);
            this.label13.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(13, 15);
            this.label13.TabIndex = 470;
            this.label13.Text = "*";
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.ForeColor = System.Drawing.Color.Blue;
            this.label14.Location = new System.Drawing.Point(267, 46);
            this.label14.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(13, 15);
            this.label14.TabIndex = 469;
            this.label14.Text = "*";
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.ForeColor = System.Drawing.Color.Blue;
            this.label15.Location = new System.Drawing.Point(601, 50);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(77, 15);
            this.label15.TabIndex = 468;
            this.label15.Text = "(dd/mm/yyyy)";
            this.label15.Visible = false;
            // 
            // dateTimePicker3
            // 
            this.dateTimePicker3.Location = new System.Drawing.Point(555, 48);
            this.dateTimePicker3.Name = "dateTimePicker3";
            this.dateTimePicker3.Size = new System.Drawing.Size(19, 20);
            this.dateTimePicker3.TabIndex = 467;
            this.dateTimePicker3.ValueChanged += new System.EventHandler(this.dateTimePicker3_ValueChanged);
            // 
            // todate
            // 
            this.todate.BackColor = System.Drawing.Color.White;
            this.todate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.todate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.todate.Location = new System.Drawing.Point(466, 48);
            this.todate.Name = "todate";
            this.todate.ReadOnly = true;
            this.todate.Size = new System.Drawing.Size(108, 21);
            this.todate.TabIndex = 466;
            this.todate.Tag = "";
            // 
            // dateTimePicker4
            // 
            this.dateTimePicker4.Location = new System.Drawing.Point(240, 44);
            this.dateTimePicker4.Name = "dateTimePicker4";
            this.dateTimePicker4.Size = new System.Drawing.Size(19, 20);
            this.dateTimePicker4.TabIndex = 465;
            this.dateTimePicker4.ValueChanged += new System.EventHandler(this.dateTimePicker4_ValueChanged);
            // 
            // fromdate
            // 
            this.fromdate.BackColor = System.Drawing.Color.White;
            this.fromdate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.fromdate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.fromdate.Location = new System.Drawing.Point(151, 44);
            this.fromdate.Name = "fromdate";
            this.fromdate.ReadOnly = true;
            this.fromdate.Size = new System.Drawing.Size(108, 21);
            this.fromdate.TabIndex = 464;
            this.fromdate.Tag = "";
            // 
            // BtnProcessASN
            // 
            this.BtnProcessASN.BackColor = System.Drawing.Color.White;
            this.BtnProcessASN.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcessASN.BackgroundImage")));
            this.BtnProcessASN.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcessASN.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcessASN.ForeColor = System.Drawing.Color.White;
            this.BtnProcessASN.Location = new System.Drawing.Point(500, 74);
            this.BtnProcessASN.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnProcessASN.Name = "BtnProcessASN";
            this.BtnProcessASN.Size = new System.Drawing.Size(90, 32);
            this.BtnProcessASN.TabIndex = 463;
            this.BtnProcessASN.Text = "&Process";
            this.BtnProcessASN.UseVisualStyleBackColor = false;
            this.BtnProcessASN.Click += new System.EventHandler(this.BtnProcessASN_Click);
            // 
            // label16
            // 
            this.label16.AutoSize = true;
            this.label16.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label16.ForeColor = System.Drawing.Color.Blue;
            this.label16.Location = new System.Drawing.Point(434, 74);
            this.label16.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label16.Name = "label16";
            this.label16.Size = new System.Drawing.Size(56, 15);
            this.label16.TabIndex = 462;
            this.label16.Text = "Press F1 ";
            this.label16.Visible = false;
            // 
            // label17
            // 
            this.label17.AutoSize = true;
            this.label17.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label17.ForeColor = System.Drawing.Color.Blue;
            this.label17.Location = new System.Drawing.Point(418, 74);
            this.label17.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label17.Name = "label17";
            this.label17.Size = new System.Drawing.Size(13, 15);
            this.label17.TabIndex = 461;
            this.label17.Text = "*";
            // 
            // TxtCustName1
            // 
            this.TxtCustName1.BackColor = System.Drawing.Color.White;
            this.TxtCustName1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustName1.Location = new System.Drawing.Point(259, 71);
            this.TxtCustName1.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.TxtCustName1.MaxLength = 50;
            this.TxtCustName1.Name = "TxtCustName1";
            this.TxtCustName1.Size = new System.Drawing.Size(154, 21);
            this.TxtCustName1.TabIndex = 460;
            this.TxtCustName1.Tag = "";
            // 
            // label19
            // 
            this.label19.AutoSize = true;
            this.label19.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label19.Location = new System.Drawing.Point(434, 50);
            this.label19.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label19.Name = "label19";
            this.label19.Size = new System.Drawing.Size(27, 15);
            this.label19.TabIndex = 458;
            this.label19.Text = "To :";
            // 
            // label20
            // 
            this.label20.AutoSize = true;
            this.label20.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label20.Location = new System.Drawing.Point(33, 46);
            this.label20.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label20.Name = "label20";
            this.label20.Size = new System.Drawing.Size(113, 15);
            this.label20.TabIndex = 457;
            this.label20.Text = "Cutt Off Date From :";
            // 
            // label21
            // 
            this.label21.AutoSize = true;
            this.label21.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label21.Location = new System.Drawing.Point(47, 73);
            this.label21.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label21.Name = "label21";
            this.label21.Size = new System.Drawing.Size(98, 15);
            this.label21.TabIndex = 456;
            this.label21.Text = "Customer Code :";
            // 
            // Txtcustcode1
            // 
            this.Txtcustcode1.BackColor = System.Drawing.Color.White;
            this.Txtcustcode1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtcustcode1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Txtcustcode1.Location = new System.Drawing.Point(149, 71);
            this.Txtcustcode1.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.Txtcustcode1.MaxLength = 50;
            this.Txtcustcode1.Name = "Txtcustcode1";
            this.Txtcustcode1.Size = new System.Drawing.Size(110, 21);
            this.Txtcustcode1.TabIndex = 455;
            this.Txtcustcode1.Tag = "";
            this.Txtcustcode1.DoubleClick += new System.EventHandler(this.Txtcustcode1_DoubleClick);
            this.Txtcustcode1.KeyDown += new System.Windows.Forms.KeyEventHandler(this.Txtcustcode1_KeyDown);
            this.Txtcustcode1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Txtcustcode1_KeyPress);
            // 
            // openFileDialog1
            // 
            this.openFileDialog1.FileName = "openFileDialog1";
            // 
            // FrmHundiGrnEntry
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.AutoValidate = System.Windows.Forms.AutoValidate.Disable;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1122, 459);
            this.Controls.Add(this.TblCtrl);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmHundiGrnEntry";
            this.Text = "Hundi Grn Entry";
            this.Load += new System.EventHandler(this.FrmHundiGrnEntry_Load);
            this.TblCtrl.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdHun)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCaliEntryRpt)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSHun)).EndInit();
            this.ASNUpload.ResumeLayout(false);
            this.ASNUpload.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.picEncodedBarCode)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TblCtrl;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label2;
        public System.Windows.Forms.TextBox TxtHunSINo;
        private System.Windows.Forms.Label lblrange;
        public System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.DateTimePicker DtpSI;
        public System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label1;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdHun;
        private System.Windows.Forms.Label lbls2;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblDelRow;
        private System.Windows.Forms.Label LblInsRow;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button Btn1Cancel;
        private System.Windows.Forms.Label lblmantory;
        private System.Windows.Forms.Label label6;
        public System.Windows.Forms.TextBox TxtSSIno;
        private System.Windows.Forms.Label lblEdit;
        private System.Windows.Forms.Button BtnShowAll;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSHun;
        public System.Windows.Forms.TextBox TxtAcccyr;
        private System.Windows.Forms.Button Btnprocess;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label7;
        public System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label label12;
        public System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Button button3;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.TextBox txtfileuploadDt;
        private System.Windows.Forms.Button BtnDtdownload;
        private System.Windows.Forms.Button BtnDtupload;
        private System.Windows.Forms.Button BtnDtBrowse;
        private System.Windows.Forms.OpenFileDialog openFileDialog1;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdCaliEntryRpt;
        private System.Windows.Forms.TabPage ASNUpload;
        private System.Windows.Forms.Label label25;
        private System.Windows.Forms.Button BtnSaveAsn;
        private System.Windows.Forms.Button BtnCancelAsn;
        private C1.Win.C1FlexGrid.C1FlexGrid c1FlexGrid1;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.Label label15;
        private System.Windows.Forms.DateTimePicker dateTimePicker3;
        private System.Windows.Forms.TextBox todate;
        private System.Windows.Forms.DateTimePicker dateTimePicker4;
        private System.Windows.Forms.TextBox fromdate;
        private System.Windows.Forms.Button BtnProcessASN;
        private System.Windows.Forms.Label label16;
        private System.Windows.Forms.Label label17;
        public System.Windows.Forms.TextBox TxtCustName1;
        private System.Windows.Forms.Label label19;
        private System.Windows.Forms.Label label20;
        private System.Windows.Forms.Label label21;
        public System.Windows.Forms.TextBox Txtcustcode1;
        private System.Windows.Forms.Button BtnBrowse;
        public System.Windows.Forms.TextBox TxtFilePath;
        public System.Windows.Forms.Label label26;
        private System.Windows.Forms.PictureBox picEncodedBarCode;
    }
}