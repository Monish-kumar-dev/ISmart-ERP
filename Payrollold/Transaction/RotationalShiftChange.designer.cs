namespace SWOT_MFG
{
    partial class RotationalShiftChange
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(RotationalShiftChange));
            this.GrdSummary = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtDeptCode = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtDeptName = new System.Windows.Forms.TextBox();
            this.LblF11 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.ChkUpload = new System.Windows.Forms.CheckBox();
            this.button4 = new System.Windows.Forms.Button();
            this.txtfileuploadDt = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.BtnBrowse = new System.Windows.Forms.Button();
            this.BtnUpload = new System.Windows.Forms.Button();
            this.C1ToDt = new C1.Win.C1Input.C1DateEdit();
            this.C1FromDt = new C1.Win.C1Input.C1DateEdit();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.button2 = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GrdShiftChange = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).BeginInit();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.C1ToDt)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.C1FromDt)).BeginInit();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdShiftChange)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdSummary
            // 
            this.GrdSummary.BackColor = System.Drawing.Color.White;
            this.GrdSummary.BackColorAlternate = System.Drawing.Color.LightGoldenrodYellow;
            this.GrdSummary.BackColorBkg = System.Drawing.Color.White;
            this.GrdSummary.BackColorFixed = System.Drawing.Color.Purple;
            this.GrdSummary.BackColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdSummary.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdSummary.Cols = 17;
            this.GrdSummary.ColumnInfo = resources.GetString("GrdSummary.ColumnInfo");
            this.GrdSummary.FixedCols = 0;
            this.GrdSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdSummary.ForeColor = System.Drawing.Color.Black;
            this.GrdSummary.ForeColorFixed = System.Drawing.Color.White;
            this.GrdSummary.ForeColorSel = System.Drawing.Color.GhostWhite;
            this.GrdSummary.GridColor = System.Drawing.Color.Black;
            this.GrdSummary.GridColorFixed = System.Drawing.Color.Black;
            this.GrdSummary.Location = new System.Drawing.Point(9, 13);
            this.GrdSummary.MergeCells = C1.Win.C1FlexGrid.Classic.MergeSettings.flexMergeRestrictColumns;
            this.GrdSummary.Name = "GrdSummary";
            this.GrdSummary.NodeClosedPicture = null;
            this.GrdSummary.NodeOpenPicture = null;
            this.GrdSummary.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.GrdSummary.OutlineCol = 0;
            this.GrdSummary.Rows = 1;
            this.GrdSummary.Size = new System.Drawing.Size(1048, 342);
            this.GrdSummary.StyleInfo = resources.GetString("GrdSummary.StyleInfo");
            this.GrdSummary.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdSummary.TabIndex = 6687;
            this.GrdSummary.TabStop = false;
            this.GrdSummary.Tree.Column = 0;
            this.GrdSummary.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.None;
            this.GrdSummary.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdSummary.Click += new System.EventHandler(this.GrdSummary_Click);
            this.GrdSummary.DoubleClick += new System.EventHandler(this.GrdSummary_DoubleClick);
            this.GrdSummary.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdSummary_KeyDown);
            this.GrdSummary.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdSummary_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(32, 40);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(110, 15);
            this.label3.TabIndex = 6689;
            this.label3.Text = "Department Code :";
            // 
            // TxtDeptCode
            // 
            this.TxtDeptCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDeptCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeptCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDeptCode.Location = new System.Drawing.Point(148, 38);
            this.TxtDeptCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDeptCode.MaxLength = 150;
            this.TxtDeptCode.Name = "TxtDeptCode";
            this.TxtDeptCode.ReadOnly = true;
            this.TxtDeptCode.Size = new System.Drawing.Size(124, 21);
            this.TxtDeptCode.TabIndex = 6690;
            this.TxtDeptCode.Tag = "S Department Code";
            this.TxtDeptCode.DoubleClick += new System.EventHandler(this.TxtDeptCode_DoubleClick);
            this.TxtDeptCode.Enter += new System.EventHandler(this.TxtDeptCode_Enter);
            this.TxtDeptCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDeptCode_KeyDown);
            this.TxtDeptCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDeptCode_KeyPress);
            this.TxtDeptCode.Leave += new System.EventHandler(this.TxtDeptCode_Leave);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(335, 40);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(115, 15);
            this.label4.TabIndex = 6691;
            this.label4.Text = "Department Name :";
            // 
            // TxtDeptName
            // 
            this.TxtDeptName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDeptName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeptName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDeptName.Location = new System.Drawing.Point(453, 38);
            this.TxtDeptName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDeptName.MaxLength = 150;
            this.TxtDeptName.Name = "TxtDeptName";
            this.TxtDeptName.ReadOnly = true;
            this.TxtDeptName.Size = new System.Drawing.Size(124, 21);
            this.TxtDeptName.TabIndex = 6692;
            this.TxtDeptName.Tag = "S Department Code";
            // 
            // LblF11
            // 
            this.LblF11.AutoSize = true;
            this.LblF11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF11.ForeColor = System.Drawing.Color.Blue;
            this.LblF11.Location = new System.Drawing.Point(278, 40);
            this.LblF11.Name = "LblF11";
            this.LblF11.Size = new System.Drawing.Size(55, 15);
            this.LblF11.TabIndex = 6693;
            this.LblF11.Text = "Press F1";
            this.LblF11.Visible = false;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(755, 13);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(89, 34);
            this.BtnSubmit.TabIndex = 6688;
            this.BtnSubmit.Text = "Process";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(854, 13);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(89, 34);
            this.BtnExport.TabIndex = 6718;
            this.BtnExport.Text = "Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.ChkUpload);
            this.groupBox1.Controls.Add(this.button4);
            this.groupBox1.Controls.Add(this.txtfileuploadDt);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.BtnBrowse);
            this.groupBox1.Controls.Add(this.BtnUpload);
            this.groupBox1.Controls.Add(this.C1ToDt);
            this.groupBox1.Controls.Add(this.C1FromDt);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.LblF11);
            this.groupBox1.Controls.Add(this.TxtDeptName);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.TxtDeptCode);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Location = new System.Drawing.Point(3, -2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1064, 91);
            this.groupBox1.TabIndex = 6719;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // ChkUpload
            // 
            this.ChkUpload.AutoSize = true;
            this.ChkUpload.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkUpload.Location = new System.Drawing.Point(630, 60);
            this.ChkUpload.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.ChkUpload.Name = "ChkUpload";
            this.ChkUpload.Size = new System.Drawing.Size(66, 19);
            this.ChkUpload.TabIndex = 6729;
            this.ChkUpload.Text = "Upload";
            this.ChkUpload.UseVisualStyleBackColor = true;
            this.ChkUpload.CheckedChanged += new System.EventHandler(this.ChkUpload_CheckedChanged);
            // 
            // button4
            // 
            this.button4.BackColor = System.Drawing.Color.White;
            this.button4.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button4.BackgroundImage")));
            this.button4.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button4.ForeColor = System.Drawing.Color.White;
            this.button4.Location = new System.Drawing.Point(964, 13);
            this.button4.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button4.Name = "button4";
            this.button4.Size = new System.Drawing.Size(89, 34);
            this.button4.TabIndex = 6728;
            this.button4.Text = "&DownLoad";
            this.button4.UseVisualStyleBackColor = false;
            this.button4.Visible = false;
            this.button4.Click += new System.EventHandler(this.button4_Click);
            // 
            // txtfileuploadDt
            // 
            this.txtfileuploadDt.BackColor = System.Drawing.SystemColors.Window;
            this.txtfileuploadDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtfileuploadDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtfileuploadDt.Location = new System.Drawing.Point(148, 63);
            this.txtfileuploadDt.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtfileuploadDt.MaxLength = 150;
            this.txtfileuploadDt.Name = "txtfileuploadDt";
            this.txtfileuploadDt.ReadOnly = true;
            this.txtfileuploadDt.Size = new System.Drawing.Size(415, 21);
            this.txtfileuploadDt.TabIndex = 6727;
            this.txtfileuploadDt.Tag = "S Department Code";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(61, 65);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(81, 15);
            this.label5.TabIndex = 6726;
            this.label5.Text = "Upload Path :";
            // 
            // BtnBrowse
            // 
            this.BtnBrowse.BackColor = System.Drawing.Color.White;
            this.BtnBrowse.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnBrowse.BackgroundImage")));
            this.BtnBrowse.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnBrowse.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnBrowse.ForeColor = System.Drawing.Color.White;
            this.BtnBrowse.Location = new System.Drawing.Point(854, 51);
            this.BtnBrowse.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnBrowse.Name = "BtnBrowse";
            this.BtnBrowse.Size = new System.Drawing.Size(89, 34);
            this.BtnBrowse.TabIndex = 6724;
            this.BtnBrowse.Text = "&Browse";
            this.BtnBrowse.UseVisualStyleBackColor = false;
            this.BtnBrowse.Click += new System.EventHandler(this.button3_Click);
            // 
            // BtnUpload
            // 
            this.BtnUpload.BackColor = System.Drawing.Color.White;
            this.BtnUpload.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnUpload.BackgroundImage")));
            this.BtnUpload.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnUpload.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnUpload.ForeColor = System.Drawing.Color.White;
            this.BtnUpload.Location = new System.Drawing.Point(755, 51);
            this.BtnUpload.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnUpload.Name = "BtnUpload";
            this.BtnUpload.Size = new System.Drawing.Size(89, 34);
            this.BtnUpload.TabIndex = 6723;
            this.BtnUpload.Text = "&Upload";
            this.BtnUpload.UseVisualStyleBackColor = false;
            this.BtnUpload.Click += new System.EventHandler(this.button1_Click);
            // 
            // C1ToDt
            // 
            this.C1ToDt.AutoOpen = false;
            this.C1ToDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            // 
            // 
            // 
            this.C1ToDt.Calendar.DayNameLength = 1;
            this.C1ToDt.FormatType = C1.Win.C1Input.FormatTypeEnum.ShortDate;
            this.C1ToDt.ImagePadding = new System.Windows.Forms.Padding(0);
            this.C1ToDt.Location = new System.Drawing.Point(454, 14);
            this.C1ToDt.Name = "C1ToDt";
            this.C1ToDt.Size = new System.Drawing.Size(100, 18);
            this.C1ToDt.TabIndex = 6722;
            this.C1ToDt.Tag = null;
            this.C1ToDt.VisibleButtons = C1.Win.C1Input.DropDownControlButtonFlags.DropDown;
            this.C1ToDt.TextChanged += new System.EventHandler(this.C1ToDt_TextChanged);
            this.C1ToDt.KeyDown += new System.Windows.Forms.KeyEventHandler(this.C1ToDt_KeyDown);
            // 
            // C1FromDt
            // 
            this.C1FromDt.AutoOpen = false;
            this.C1FromDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            // 
            // 
            // 
            this.C1FromDt.Calendar.DayNameLength = 1;
            this.C1FromDt.FormatType = C1.Win.C1Input.FormatTypeEnum.ShortDate;
            this.C1FromDt.ImagePadding = new System.Windows.Forms.Padding(0);
            this.C1FromDt.Location = new System.Drawing.Point(148, 14);
            this.C1FromDt.Name = "C1FromDt";
            this.C1FromDt.Size = new System.Drawing.Size(100, 18);
            this.C1FromDt.TabIndex = 6721;
            this.C1FromDt.Tag = null;
            this.C1FromDt.VisibleButtons = C1.Win.C1Input.DropDownControlButtonFlags.DropDown;
            this.C1FromDt.TextChanged += new System.EventHandler(this.C1FromDt_TextChanged);
            this.C1FromDt.KeyDown += new System.Windows.Forms.KeyEventHandler(this.C1FromDt_KeyDown);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(394, 15);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 6720;
            this.label2.Text = "To Date :";
            this.label2.Click += new System.EventHandler(this.label2_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(71, 15);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 6719;
            this.label1.Text = "From Date :";
            this.label1.Click += new System.EventHandler(this.label1_Click);
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.White;
            this.button2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button2.BackgroundImage")));
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.White;
            this.button2.Location = new System.Drawing.Point(425, 362);
            this.button2.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(100, 34);
            this.button2.TabIndex = 6720;
            this.button2.Text = "&Submit";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(525, 362);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 6721;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdSummary);
            this.groupBox2.Controls.Add(this.GrdShiftChange);
            this.groupBox2.Controls.Add(this.BtnCancel);
            this.groupBox2.Controls.Add(this.button2);
            this.groupBox2.Location = new System.Drawing.Point(3, 88);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1064, 401);
            this.groupBox2.TabIndex = 6722;
            this.groupBox2.TabStop = false;
            // 
            // GrdShiftChange
            // 
            this.GrdShiftChange.BackColor = System.Drawing.Color.White;
            this.GrdShiftChange.BackColorAlternate = System.Drawing.Color.LightGoldenrodYellow;
            this.GrdShiftChange.BackColorBkg = System.Drawing.Color.White;
            this.GrdShiftChange.BackColorFixed = System.Drawing.Color.Purple;
            this.GrdShiftChange.BackColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdShiftChange.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdShiftChange.Cols = 17;
            this.GrdShiftChange.ColumnInfo = resources.GetString("GrdShiftChange.ColumnInfo");
            this.GrdShiftChange.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdShiftChange.ForeColor = System.Drawing.Color.Black;
            this.GrdShiftChange.ForeColorFixed = System.Drawing.Color.White;
            this.GrdShiftChange.ForeColorSel = System.Drawing.Color.GhostWhite;
            this.GrdShiftChange.GridColor = System.Drawing.Color.Black;
            this.GrdShiftChange.GridColorFixed = System.Drawing.Color.Black;
            this.GrdShiftChange.Location = new System.Drawing.Point(8, 13);
            this.GrdShiftChange.MergeCells = C1.Win.C1FlexGrid.Classic.MergeSettings.flexMergeRestrictColumns;
            this.GrdShiftChange.Name = "GrdShiftChange";
            this.GrdShiftChange.NodeClosedPicture = null;
            this.GrdShiftChange.NodeOpenPicture = null;
            this.GrdShiftChange.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.GrdShiftChange.OutlineCol = 0;
            this.GrdShiftChange.Rows = 1;
            this.GrdShiftChange.Size = new System.Drawing.Size(1049, 342);
            this.GrdShiftChange.StyleInfo = resources.GetString("GrdShiftChange.StyleInfo");
            this.GrdShiftChange.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdShiftChange.TabIndex = 6722;
            this.GrdShiftChange.TabStop = false;
            this.GrdShiftChange.Tree.Column = 0;
            this.GrdShiftChange.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.None;
            this.GrdShiftChange.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // openFileDialog1
            // 
            this.openFileDialog1.FileName = "openFileDialog1";
            // 
            // RotationalShiftChange
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1068, 494);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "RotationalShiftChange";
            this.Text = "Rotational Shift Change";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.RotationalShiftReport_FormClosing);
            this.Load += new System.EventHandler(this.RotationalShiftReport_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.C1ToDt)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.C1FromDt)).EndInit();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdShiftChange)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdSummary;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtDeptCode;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtDeptName;
        private System.Windows.Forms.Label LblF11;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.GroupBox groupBox1;
        private C1.Win.C1Input.C1DateEdit C1ToDt;
        private C1.Win.C1Input.C1DateEdit C1FromDt;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnUpload;
        private System.Windows.Forms.Button BtnBrowse;
        private System.Windows.Forms.OpenFileDialog openFileDialog1;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox txtfileuploadDt;
        private System.Windows.Forms.Button button4;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdShiftChange;
        private System.Windows.Forms.CheckBox ChkUpload;
    }
}