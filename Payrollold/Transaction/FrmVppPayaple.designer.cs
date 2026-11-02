namespace SWOT_MFG
{
    partial class FrmVppPayaple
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmVppPayaple));
            this.Tbctrl = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.CmbPayable = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.TxtTranNo = new System.Windows.Forms.TextBox();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.CmbAccYear = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.LblTranNo = new System.Windows.Forms.Label();
            this.LblDate = new System.Windows.Forms.Label();
            this.LblAccYear = new System.Windows.Forms.Label();
            this.LblTDate = new System.Windows.Forms.Label();
            this.TxtTranDate = new System.Windows.Forms.TextBox();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.GrpMedical = new System.Windows.Forms.GroupBox();
            this.GrdMedical = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.VPPLTA = new System.Windows.Forms.GroupBox();
            this.GrdLTA = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GRPVPP = new System.Windows.Forms.GroupBox();
            this.GrdVppPayable = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Edit = new System.Windows.Forms.TabPage();
            this.CmbAcc = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.GrdSVppPayable = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblSTranNo = new System.Windows.Forms.Label();
            this.TxtSTranNo = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.Tbctrl.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.GrpMedical.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMedical)).BeginInit();
            this.VPPLTA.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLTA)).BeginInit();
            this.GRPVPP.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdVppPayable)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSVppPayable)).BeginInit();
            this.SuspendLayout();
            // 
            // Tbctrl
            // 
            this.Tbctrl.Controls.Add(this.Add);
            this.Tbctrl.Controls.Add(this.Edit);
            this.Tbctrl.Location = new System.Drawing.Point(-1, 1);
            this.Tbctrl.Name = "Tbctrl";
            this.Tbctrl.SelectedIndex = 0;
            this.Tbctrl.Size = new System.Drawing.Size(1284, 487);
            this.Tbctrl.TabIndex = 0;
            this.Tbctrl.SelectedIndexChanged += new System.EventHandler(this.Tbctrl_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1276, 459);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.CmbPayable);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.LblMandatory);
            this.groupBox1.Controls.Add(this.TxtTranNo);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.CmbAccYear);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.LblTranNo);
            this.groupBox1.Controls.Add(this.LblDate);
            this.groupBox1.Controls.Add(this.LblAccYear);
            this.groupBox1.Controls.Add(this.LblTDate);
            this.groupBox1.Controls.Add(this.TxtTranDate);
            this.groupBox1.Controls.Add(this.DTP5);
            this.groupBox1.Controls.Add(this.GrpMedical);
            this.groupBox1.Controls.Add(this.VPPLTA);
            this.groupBox1.Controls.Add(this.GRPVPP);
            this.groupBox1.Location = new System.Drawing.Point(2, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1278, 456);
            this.groupBox1.TabIndex = 288;
            this.groupBox1.TabStop = false;
            // 
            // CmbPayable
            // 
            this.CmbPayable.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPayable.FormattingEnabled = true;
            this.CmbPayable.Items.AddRange(new object[] {
            "VPP",
            "LTA",
            "Medical"});
            this.CmbPayable.Location = new System.Drawing.Point(172, 20);
            this.CmbPayable.Name = "CmbPayable";
            this.CmbPayable.Size = new System.Drawing.Size(145, 23);
            this.CmbPayable.TabIndex = 449;
            this.CmbPayable.Tag = "S Payable Type";
            this.CmbPayable.SelectedIndexChanged += new System.EventHandler(this.CmbPayable_SelectedIndexChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(83, 23);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(86, 15);
            this.label1.TabIndex = 448;
            this.label1.Text = "Payable Type :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(640, 414);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 447;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(539, 414);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 446;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(1153, 438);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 444;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // TxtTranNo
            // 
            this.TxtTranNo.BackColor = System.Drawing.Color.White;
            this.TxtTranNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTranNo.Location = new System.Drawing.Point(450, 22);
            this.TxtTranNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTranNo.Name = "TxtTranNo";
            this.TxtTranNo.ReadOnly = true;
            this.TxtTranNo.Size = new System.Drawing.Size(130, 21);
            this.TxtTranNo.TabIndex = 285;
            this.TxtTranNo.Tag = "S Transaction No";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(1108, 16);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(88, 28);
            this.BtnProcess.TabIndex = 284;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // CmbAccYear
            // 
            this.CmbAccYear.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbAccYear.FormattingEnabled = true;
            this.CmbAccYear.Location = new System.Drawing.Point(672, 19);
            this.CmbAccYear.Name = "CmbAccYear";
            this.CmbAccYear.Size = new System.Drawing.Size(128, 23);
            this.CmbAccYear.TabIndex = 287;
            this.CmbAccYear.Tag = "S Account Year";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(982, 23);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 283;
            this.label3.Text = "*";
            // 
            // LblTranNo
            // 
            this.LblTranNo.AutoSize = true;
            this.LblTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTranNo.Location = new System.Drawing.Point(351, 23);
            this.LblTranNo.Name = "LblTranNo";
            this.LblTranNo.Size = new System.Drawing.Size(96, 15);
            this.LblTranNo.TabIndex = 278;
            this.LblTranNo.Text = "Transaction No :";
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(998, 22);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(77, 15);
            this.LblDate.TabIndex = 282;
            this.LblDate.Text = "(dd/MM/yyyy)";
            this.LblDate.Visible = false;
            // 
            // LblAccYear
            // 
            this.LblAccYear.AutoSize = true;
            this.LblAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAccYear.Location = new System.Drawing.Point(586, 22);
            this.LblAccYear.Name = "LblAccYear";
            this.LblAccYear.Size = new System.Drawing.Size(84, 15);
            this.LblAccYear.TabIndex = 286;
            this.LblAccYear.Text = "Account Year :";
            // 
            // LblTDate
            // 
            this.LblTDate.AutoSize = true;
            this.LblTDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTDate.Location = new System.Drawing.Point(842, 24);
            this.LblTDate.Name = "LblTDate";
            this.LblTDate.Size = new System.Drawing.Size(42, 15);
            this.LblTDate.TabIndex = 279;
            this.LblTDate.Text = " Date :";
            // 
            // TxtTranDate
            // 
            this.TxtTranDate.BackColor = System.Drawing.Color.White;
            this.TxtTranDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTranDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTranDate.Location = new System.Drawing.Point(888, 21);
            this.TxtTranDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTranDate.Name = "TxtTranDate";
            this.TxtTranDate.ReadOnly = true;
            this.TxtTranDate.Size = new System.Drawing.Size(91, 21);
            this.TxtTranDate.TabIndex = 280;
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(961, 21);
            this.DTP5.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 281;
            // 
            // GrpMedical
            // 
            this.GrpMedical.Controls.Add(this.GrdMedical);
            this.GrpMedical.Location = new System.Drawing.Point(1, 49);
            this.GrpMedical.Name = "GrpMedical";
            this.GrpMedical.Size = new System.Drawing.Size(1273, 360);
            this.GrpMedical.TabIndex = 451;
            this.GrpMedical.TabStop = false;
            // 
            // GrdMedical
            // 
            this.GrdMedical.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdMedical.ColumnInfo = resources.GetString("GrdMedical.ColumnInfo");
            this.GrdMedical.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdMedical.Location = new System.Drawing.Point(6, 20);
            this.GrdMedical.Name = "GrdMedical";
            this.GrdMedical.Rows.Count = 2;
            this.GrdMedical.Rows.DefaultSize = 20;
            this.GrdMedical.Size = new System.Drawing.Size(1264, 334);
            this.GrdMedical.StyleInfo = resources.GetString("GrdMedical.StyleInfo");
            this.GrdMedical.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdMedical.TabIndex = 447;
            this.GrdMedical.TabStop = false;
            // 
            // VPPLTA
            // 
            this.VPPLTA.Controls.Add(this.GrdLTA);
            this.VPPLTA.Location = new System.Drawing.Point(-2, 49);
            this.VPPLTA.Name = "VPPLTA";
            this.VPPLTA.Size = new System.Drawing.Size(1276, 360);
            this.VPPLTA.TabIndex = 446;
            this.VPPLTA.TabStop = false;
            // 
            // GrdLTA
            // 
            this.GrdLTA.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdLTA.ColumnInfo = resources.GetString("GrdLTA.ColumnInfo");
            this.GrdLTA.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdLTA.Location = new System.Drawing.Point(6, 20);
            this.GrdLTA.Name = "GrdLTA";
            this.GrdLTA.Rows.Count = 2;
            this.GrdLTA.Rows.DefaultSize = 20;
            this.GrdLTA.Size = new System.Drawing.Size(1268, 330);
            this.GrdLTA.StyleInfo = resources.GetString("GrdLTA.StyleInfo");
            this.GrdLTA.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdLTA.TabIndex = 446;
            this.GrdLTA.TabStop = false;
            // 
            // GRPVPP
            // 
            this.GRPVPP.Controls.Add(this.GrdVppPayable);
            this.GRPVPP.Location = new System.Drawing.Point(1, 49);
            this.GRPVPP.Name = "GRPVPP";
            this.GRPVPP.Size = new System.Drawing.Size(1273, 356);
            this.GRPVPP.TabIndex = 450;
            this.GRPVPP.TabStop = false;
            // 
            // GrdVppPayable
            // 
            this.GrdVppPayable.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdVppPayable.ColumnInfo = resources.GetString("GrdVppPayable.ColumnInfo");
            this.GrdVppPayable.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdVppPayable.Location = new System.Drawing.Point(6, 20);
            this.GrdVppPayable.Name = "GrdVppPayable";
            this.GrdVppPayable.Rows.Count = 2;
            this.GrdVppPayable.Rows.DefaultSize = 20;
            this.GrdVppPayable.Size = new System.Drawing.Size(1260, 329);
            this.GrdVppPayable.StyleInfo = resources.GetString("GrdVppPayable.StyleInfo");
            this.GrdVppPayable.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdVppPayable.TabIndex = 445;
            this.GrdVppPayable.TabStop = false;
            this.GrdVppPayable.CellChanged += new C1.Win.C1FlexGrid.RowColEventHandler(this.GrdVppPayable_CellChanged);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.CmbAcc);
            this.Edit.Controls.Add(this.label2);
            this.Edit.Controls.Add(this.GrdSVppPayable);
            this.Edit.Controls.Add(this.LblHelp);
            this.Edit.Controls.Add(this.LblSTranNo);
            this.Edit.Controls.Add(this.TxtSTranNo);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1276, 459);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // CmbAcc
            // 
            this.CmbAcc.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbAcc.FormattingEnabled = true;
            this.CmbAcc.Location = new System.Drawing.Point(785, 26);
            this.CmbAcc.Name = "CmbAcc";
            this.CmbAcc.Size = new System.Drawing.Size(128, 23);
            this.CmbAcc.TabIndex = 451;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(696, 26);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(84, 15);
            this.label2.TabIndex = 450;
            this.label2.Text = "Account Year :";
            // 
            // GrdSVppPayable
            // 
            this.GrdSVppPayable.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdSVppPayable.ColumnInfo = resources.GetString("GrdSVppPayable.ColumnInfo");
            this.GrdSVppPayable.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdSVppPayable.Location = new System.Drawing.Point(227, 64);
            this.GrdSVppPayable.Name = "GrdSVppPayable";
            this.GrdSVppPayable.Rows.Count = 2;
            this.GrdSVppPayable.Rows.DefaultSize = 20;
            this.GrdSVppPayable.Size = new System.Drawing.Size(823, 381);
            this.GrdSVppPayable.StyleInfo = resources.GetString("GrdSVppPayable.StyleInfo");
            this.GrdSVppPayable.TabIndex = 449;
            this.GrdSVppPayable.TabStop = false;
            this.GrdSVppPayable.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdSVppPayable_MouseClick);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(508, 26);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 448;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblSTranNo
            // 
            this.LblSTranNo.AutoSize = true;
            this.LblSTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSTranNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSTranNo.Location = new System.Drawing.Point(295, 26);
            this.LblSTranNo.Name = "LblSTranNo";
            this.LblSTranNo.Size = new System.Drawing.Size(96, 15);
            this.LblSTranNo.TabIndex = 447;
            this.LblSTranNo.Text = "Transaction No :";
            // 
            // TxtSTranNo
            // 
            this.TxtSTranNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSTranNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSTranNo.Location = new System.Drawing.Point(396, 24);
            this.TxtSTranNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSTranNo.MaxLength = 50;
            this.TxtSTranNo.Name = "TxtSTranNo";
            this.TxtSTranNo.Size = new System.Drawing.Size(110, 21);
            this.TxtSTranNo.TabIndex = 445;
            this.TxtSTranNo.Tag = "";
            this.TxtSTranNo.TextChanged += new System.EventHandler(this.TxtSTranNo_TextChanged);
            this.TxtSTranNo.DoubleClick += new System.EventHandler(this.TxtSTranNo_DoubleClick);
            this.TxtSTranNo.Enter += new System.EventHandler(this.TxtSTranNo_Enter);
            this.TxtSTranNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSTranNo_KeyDown);
            this.TxtSTranNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSTranNo_KeyPress);
            this.TxtSTranNo.Leave += new System.EventHandler(this.TxtSTranNo_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(934, 15);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 446;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            // 
            // FrmVppPayaple
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1284, 489);
            this.Controls.Add(this.Tbctrl);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmVppPayaple";
            this.Text = "Payaple";
            this.Activated += new System.EventHandler(this.FrmVppPayaple_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmVppPayaple_FormClosing);
            this.Load += new System.EventHandler(this.FrmVppPayaple_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmVppPayaple_KeyPress);
            this.Tbctrl.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.GrpMedical.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdMedical)).EndInit();
            this.VPPLTA.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdLTA)).EndInit();
            this.GRPVPP.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdVppPayable)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSVppPayable)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl Tbctrl;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.ComboBox CmbAccYear;
        private System.Windows.Forms.Label LblAccYear;
        private System.Windows.Forms.TextBox TxtTranNo;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.Label LblTDate;
        private System.Windows.Forms.Label LblTranNo;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox TxtTranDate;
        private System.Windows.Forms.GroupBox groupBox1;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdVppPayable;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.ComboBox CmbAcc;
        private System.Windows.Forms.Label label2;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSVppPayable;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblSTranNo;
        private System.Windows.Forms.TextBox TxtSTranNo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.ComboBox CmbPayable;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.GroupBox GRPVPP;
        private System.Windows.Forms.GroupBox VPPLTA;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdLTA;
        private System.Windows.Forms.GroupBox GrpMedical;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdMedical;
    }
}