namespace SWOT_MFG
{
    partial class FrmOperatorSkillAssesment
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOperatorSkillAssesment));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.DTPEnt = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.TxtAccyear = new System.Windows.Forms.TextBox();
            this.TxtEmpCode = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.C1flexEvaluation = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.TbAdd = new System.Windows.Forms.TabPage();
            this.C1flexData = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.TxtAppCode = new System.Windows.Forms.TextBox();
            this.TxtRemarks = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.LblApprovedHelp = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtApprovedBy = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TbEdit = new System.Windows.Forms.TabPage();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.FlxParticipants = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.BtnGet = new System.Windows.Forms.Button();
            this.label10 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.BtnShow = new System.Windows.Forms.Button();
            this.LblTo = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtSEntryNo = new System.Windows.Forms.TextBox();
            this.LblFr = new System.Windows.Forms.Label();
            this.LblSHlp = new System.Windows.Forms.Label();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.C1flexEvaluation)).BeginInit();
            this.tabControl1.SuspendLayout();
            this.TbAdd.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.C1flexData)).BeginInit();
            this.TbEdit.SuspendLayout();
            this.groupBox4.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxParticipants)).BeginInit();
            this.groupBox3.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.label8);
            this.groupBox1.Controls.Add(this.TxtEmployeeName);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.DTPEnt);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.TxtAccyear);
            this.groupBox1.Controls.Add(this.TxtEmpCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(882, 65);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(331, 41);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(48, 13);
            this.label8.TabIndex = 53;
            this.label8.Text = "Press F1";
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Location = new System.Drawing.Point(81, 37);
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.Size = new System.Drawing.Size(244, 20);
            this.TxtEmployeeName.TabIndex = 52;
            this.TxtEmployeeName.DoubleClick += new System.EventHandler(this.TxtEmployeeName_DoubleClick);
            this.TxtEmployeeName.Enter += new System.EventHandler(this.TxtEmployeeName_Enter);
            this.TxtEmployeeName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeName_KeyDown);
            this.TxtEmployeeName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeName_KeyPress);
            this.TxtEmployeeName.Leave += new System.EventHandler(this.TxtEmployeeName_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(18, 38);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(61, 15);
            this.label3.TabIndex = 51;
            this.label3.Text = "Operator :";
            // 
            // DTPEnt
            // 
            this.DTPEnt.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTPEnt.Location = new System.Drawing.Point(762, 14);
            this.DTPEnt.Name = "DTPEnt";
            this.DTPEnt.Size = new System.Drawing.Size(103, 20);
            this.DTPEnt.TabIndex = 50;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(20, 14);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(59, 15);
            this.label2.TabIndex = 46;
            this.label2.Text = "Entry No :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(662, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(95, 15);
            this.label1.TabIndex = 49;
            this.label1.Text = " Evalution Date :";
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Enabled = false;
            this.TxtEntryNo.Location = new System.Drawing.Point(81, 12);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(142, 20);
            this.TxtEntryNo.TabIndex = 47;
            // 
            // TxtAccyear
            // 
            this.TxtAccyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccyear.Location = new System.Drawing.Point(222, 12);
            this.TxtAccyear.Name = "TxtAccyear";
            this.TxtAccyear.ReadOnly = true;
            this.TxtAccyear.Size = new System.Drawing.Size(103, 20);
            this.TxtAccyear.TabIndex = 48;
            // 
            // TxtEmpCode
            // 
            this.TxtEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpCode.Location = new System.Drawing.Point(81, 37);
            this.TxtEmpCode.Name = "TxtEmpCode";
            this.TxtEmpCode.Size = new System.Drawing.Size(244, 20);
            this.TxtEmpCode.TabIndex = 54;
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.C1flexEvaluation);
            this.groupBox2.Location = new System.Drawing.Point(4, 67);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(878, 298);
            this.groupBox2.TabIndex = 2;
            this.groupBox2.TabStop = false;
            // 
            // C1flexEvaluation
            // 
            this.C1flexEvaluation.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.C1flexEvaluation.BackColor = System.Drawing.Color.Transparent;
            this.C1flexEvaluation.BackColorAlternate = System.Drawing.Color.Transparent;
            this.C1flexEvaluation.BackColorFixed = System.Drawing.Color.Moccasin;
            this.C1flexEvaluation.BackColorSel = System.Drawing.Color.OliveDrab;
            this.C1flexEvaluation.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.C1flexEvaluation.Cols = 14;
            this.C1flexEvaluation.ColumnInfo = resources.GetString("C1flexEvaluation.ColumnInfo");
            this.C1flexEvaluation.Dock = System.Windows.Forms.DockStyle.Fill;
            this.C1flexEvaluation.FixedCols = 0;
            this.C1flexEvaluation.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.C1flexEvaluation.ForeColor = System.Drawing.Color.Black;
            this.C1flexEvaluation.ForeColorFixed = System.Drawing.Color.Black;
            this.C1flexEvaluation.ForeColorSel = System.Drawing.Color.White;
            this.C1flexEvaluation.GridColor = System.Drawing.Color.Silver;
            this.C1flexEvaluation.GridColorFixed = System.Drawing.Color.Black;
            this.C1flexEvaluation.Location = new System.Drawing.Point(3, 16);
            this.C1flexEvaluation.Name = "C1flexEvaluation";
            this.C1flexEvaluation.NodeClosedPicture = null;
            this.C1flexEvaluation.NodeOpenPicture = null;
            this.C1flexEvaluation.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.C1flexEvaluation.OutlineCol = 0;
            this.C1flexEvaluation.Rows = 1;
            this.C1flexEvaluation.Size = new System.Drawing.Size(872, 279);
            this.C1flexEvaluation.StyleInfo = resources.GetString("C1flexEvaluation.StyleInfo");
            this.C1flexEvaluation.TabIndex = 3;
            this.C1flexEvaluation.Tree.Column = 0;
            this.C1flexEvaluation.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.C1flexEvaluation.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(337, 458);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 24;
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
            this.BtnCancel.Location = new System.Drawing.Point(420, 458);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 25;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.TbAdd);
            this.tabControl1.Controls.Add(this.TbEdit);
            this.tabControl1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tabControl1.Location = new System.Drawing.Point(0, 0);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(896, 530);
            this.tabControl1.TabIndex = 26;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // TbAdd
            // 
            this.TbAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbAdd.Controls.Add(this.C1flexData);
            this.TbAdd.Controls.Add(this.TxtAppCode);
            this.TbAdd.Controls.Add(this.TxtRemarks);
            this.TbAdd.Controls.Add(this.label5);
            this.TbAdd.Controls.Add(this.LblApprovedHelp);
            this.TbAdd.Controls.Add(this.groupBox1);
            this.TbAdd.Controls.Add(this.label7);
            this.TbAdd.Controls.Add(this.BtnSubmit);
            this.TbAdd.Controls.Add(this.TxtApprovedBy);
            this.TbAdd.Controls.Add(this.groupBox2);
            this.TbAdd.Controls.Add(this.label4);
            this.TbAdd.Controls.Add(this.BtnCancel);
            this.TbAdd.Location = new System.Drawing.Point(4, 22);
            this.TbAdd.Name = "TbAdd";
            this.TbAdd.Padding = new System.Windows.Forms.Padding(3);
            this.TbAdd.Size = new System.Drawing.Size(888, 504);
            this.TbAdd.TabIndex = 0;
            this.TbAdd.Text = "Add";
            // 
            // C1flexData
            // 
            this.C1flexData.BackColor = System.Drawing.Color.GhostWhite;
            this.C1flexData.BackColorAlternate = System.Drawing.Color.GhostWhite;
            this.C1flexData.BackColorBkg = System.Drawing.Color.Lavender;
            this.C1flexData.BackColorFixed = System.Drawing.Color.MidnightBlue;
            this.C1flexData.BackColorSel = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(128)))), ((int)(((byte)(255)))));
            this.C1flexData.Cols = 2;
            this.C1flexData.ColumnInfo = "2,1,0,0,0,95,Columns:1{Width:300;Caption:\"Evaluation Criteria\";StyleFixed:\"TextAl" +
    "ign:CenterCenter;\";}\t";
            this.C1flexData.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.C1flexData.ForeColor = System.Drawing.Color.MidnightBlue;
            this.C1flexData.ForeColorFixed = System.Drawing.Color.Lavender;
            this.C1flexData.ForeColorSel = System.Drawing.Color.Black;
            this.C1flexData.GridColor = System.Drawing.Color.RoyalBlue;
            this.C1flexData.GridColorFixed = System.Drawing.Color.Black;
            this.C1flexData.Location = new System.Drawing.Point(536, 369);
            this.C1flexData.Name = "C1flexData";
            this.C1flexData.NodeClosedPicture = null;
            this.C1flexData.NodeOpenPicture = null;
            this.C1flexData.OutlineCol = -1;
            this.C1flexData.Size = new System.Drawing.Size(348, 128);
            this.C1flexData.StyleInfo = resources.GetString("C1flexData.StyleInfo");
            this.C1flexData.TabIndex = 19802;
            this.C1flexData.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // TxtAppCode
            // 
            this.TxtAppCode.BackColor = System.Drawing.Color.White;
            this.TxtAppCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAppCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAppCode.Location = new System.Drawing.Point(169, 408);
            this.TxtAppCode.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtAppCode.Name = "TxtAppCode";
            this.TxtAppCode.Size = new System.Drawing.Size(159, 21);
            this.TxtAppCode.TabIndex = 19801;
            this.TxtAppCode.Tag = "S Approved By";
            this.TxtAppCode.DoubleClick += new System.EventHandler(this.TxtAppCode_DoubleClick);
            this.TxtAppCode.Enter += new System.EventHandler(this.TxtAppCode_Enter);
            this.TxtAppCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtAppCode_KeyDown);
            this.TxtAppCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtAppCode_KeyPress);
            this.TxtAppCode.Leave += new System.EventHandler(this.TxtAppCode_Leave);
            // 
            // TxtRemarks
            // 
            this.TxtRemarks.BackColor = System.Drawing.Color.White;
            this.TxtRemarks.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRemarks.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRemarks.Location = new System.Drawing.Point(169, 380);
            this.TxtRemarks.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtRemarks.Name = "TxtRemarks";
            this.TxtRemarks.Size = new System.Drawing.Size(353, 21);
            this.TxtRemarks.TabIndex = 19800;
            this.TxtRemarks.Tag = "S Approved By";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Black;
            this.label5.Location = new System.Drawing.Point(11, 381);
            this.label5.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(156, 15);
            this.label5.TabIndex = 19799;
            this.label5.Text = "Evaluator Remarks (if any) :";
            // 
            // LblApprovedHelp
            // 
            this.LblApprovedHelp.AutoSize = true;
            this.LblApprovedHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblApprovedHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblApprovedHelp.Location = new System.Drawing.Point(351, 412);
            this.LblApprovedHelp.Name = "LblApprovedHelp";
            this.LblApprovedHelp.Size = new System.Drawing.Size(58, 15);
            this.LblApprovedHelp.TabIndex = 19798;
            this.LblApprovedHelp.Text = "Press F1 ";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(333, 412);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(13, 15);
            this.label7.TabIndex = 19795;
            this.label7.Text = "*";
            // 
            // TxtApprovedBy
            // 
            this.TxtApprovedBy.BackColor = System.Drawing.Color.White;
            this.TxtApprovedBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtApprovedBy.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtApprovedBy.Location = new System.Drawing.Point(169, 408);
            this.TxtApprovedBy.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtApprovedBy.Name = "TxtApprovedBy";
            this.TxtApprovedBy.Size = new System.Drawing.Size(159, 21);
            this.TxtApprovedBy.TabIndex = 19797;
            this.TxtApprovedBy.Tag = "S Approved By";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Black;
            this.label4.Location = new System.Drawing.Point(87, 408);
            this.label4.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(80, 15);
            this.label4.TabIndex = 19796;
            this.label4.Text = "Approved By :";
            // 
            // TbEdit
            // 
            this.TbEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbEdit.Controls.Add(this.groupBox4);
            this.TbEdit.Controls.Add(this.groupBox3);
            this.TbEdit.Location = new System.Drawing.Point(4, 22);
            this.TbEdit.Name = "TbEdit";
            this.TbEdit.Padding = new System.Windows.Forms.Padding(3);
            this.TbEdit.Size = new System.Drawing.Size(888, 504);
            this.TbEdit.TabIndex = 1;
            this.TbEdit.Text = "Edit";
            // 
            // groupBox4
            // 
            this.groupBox4.Controls.Add(this.FlxParticipants);
            this.groupBox4.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox4.Location = new System.Drawing.Point(3, 77);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(882, 424);
            this.groupBox4.TabIndex = 3;
            this.groupBox4.TabStop = false;
            // 
            // FlxParticipants
            // 
            this.FlxParticipants.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Both;
            this.FlxParticipants.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlxParticipants.ColumnInfo = resources.GetString("FlxParticipants.ColumnInfo");
            this.FlxParticipants.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxParticipants.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxParticipants.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxParticipants.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxParticipants.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxParticipants.Location = new System.Drawing.Point(3, 16);
            this.FlxParticipants.Name = "FlxParticipants";
            this.FlxParticipants.Rows.Count = 2;
            this.FlxParticipants.Rows.DefaultSize = 20;
            this.FlxParticipants.Rows.MaxSize = 40;
            this.FlxParticipants.Rows.MinSize = 20;
            this.FlxParticipants.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlxParticipants.ShowCursor = true;
            this.FlxParticipants.Size = new System.Drawing.Size(876, 405);
            this.FlxParticipants.StyleInfo = resources.GetString("FlxParticipants.StyleInfo");
            this.FlxParticipants.TabIndex = 19760;
            this.FlxParticipants.Tag = "";
            this.FlxParticipants.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxParticipants_MouseClick);
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.BtnGet);
            this.groupBox3.Controls.Add(this.label10);
            this.groupBox3.Controls.Add(this.DTP2);
            this.groupBox3.Controls.Add(this.BtnShow);
            this.groupBox3.Controls.Add(this.LblTo);
            this.groupBox3.Controls.Add(this.button1);
            this.groupBox3.Controls.Add(this.DTP1);
            this.groupBox3.Controls.Add(this.TxtSEntryNo);
            this.groupBox3.Controls.Add(this.LblFr);
            this.groupBox3.Controls.Add(this.LblSHlp);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox3.Location = new System.Drawing.Point(3, 3);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(882, 74);
            this.groupBox3.TabIndex = 2;
            this.groupBox3.TabStop = false;
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(741, 20);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 19767;
            this.BtnGet.Text = "&Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(138, 16);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(59, 15);
            this.label10.TabIndex = 19757;
            this.label10.Text = "Entry No :";
            // 
            // DTP2
            // 
            this.DTP2.CustomFormat = "dd/MMM/yyyy";
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP2.Location = new System.Drawing.Point(371, 45);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(106, 20);
            this.DTP2.TabIndex = 19765;
            // 
            // BtnShow
            // 
            this.BtnShow.BackColor = System.Drawing.Color.White;
            this.BtnShow.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShow.BackgroundImage")));
            this.BtnShow.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShow.ForeColor = System.Drawing.Color.White;
            this.BtnShow.Location = new System.Drawing.Point(579, 20);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(75, 30);
            this.BtnShow.TabIndex = 19761;
            this.BtnShow.Text = "&All";
            this.BtnShow.UseVisualStyleBackColor = false;
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(338, 46);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(30, 15);
            this.LblTo.TabIndex = 19766;
            this.LblTo.Text = "To : ";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(660, 20);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 19762;
            this.button1.Text = "C&lear";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // DTP1
            // 
            this.DTP1.CustomFormat = "dd/MMM/yyyy";
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP1.Location = new System.Drawing.Point(202, 44);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(106, 20);
            this.DTP1.TabIndex = 19763;
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Location = new System.Drawing.Point(202, 15);
            this.TxtSEntryNo.Name = "TxtSEntryNo";
            this.TxtSEntryNo.ReadOnly = true;
            this.TxtSEntryNo.Size = new System.Drawing.Size(238, 20);
            this.TxtSEntryNo.TabIndex = 19758;
            this.TxtSEntryNo.DoubleClick += new System.EventHandler(this.TxtSEntryNo_DoubleClick);
            this.TxtSEntryNo.Enter += new System.EventHandler(this.TxtSEntryNo_Enter);
            this.TxtSEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEntryNo_KeyDown);
            this.TxtSEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEntryNo_KeyPress);
            this.TxtSEntryNo.Leave += new System.EventHandler(this.TxtSEntryNo_Leave);
            // 
            // LblFr
            // 
            this.LblFr.AutoSize = true;
            this.LblFr.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFr.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFr.Location = new System.Drawing.Point(153, 45);
            this.LblFr.Name = "LblFr";
            this.LblFr.Size = new System.Drawing.Size(45, 15);
            this.LblFr.TabIndex = 19764;
            this.LblFr.Text = "From : ";
            // 
            // LblSHlp
            // 
            this.LblSHlp.AutoSize = true;
            this.LblSHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblSHlp.Location = new System.Drawing.Point(444, 19);
            this.LblSHlp.Name = "LblSHlp";
            this.LblSHlp.Size = new System.Drawing.Size(48, 13);
            this.LblSHlp.TabIndex = 19759;
            this.LblSHlp.Text = "Press F1";
            // 
            // FrmOperatorSkillAssesment
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(896, 530);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOperatorSkillAssesment";
            this.Text = "Operator Skill Assessment";
            this.Load += new System.EventHandler(this.FrmOperatorSkillAssesment_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.C1flexEvaluation)).EndInit();
            this.tabControl1.ResumeLayout(false);
            this.TbAdd.ResumeLayout(false);
            this.TbAdd.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.C1flexData)).EndInit();
            this.TbEdit.ResumeLayout(false);
            this.groupBox4.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxParticipants)).EndInit();
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic C1flexEvaluation;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage TbAdd;
        private System.Windows.Forms.TabPage TbEdit;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DateTimePicker DTPEnt;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.TextBox TxtAccyear;
        private System.Windows.Forms.TextBox TxtEmpCode;
        private System.Windows.Forms.GroupBox groupBox4;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxParticipants;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Button BtnShow;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtSEntryNo;
        private System.Windows.Forms.Label LblFr;
        private System.Windows.Forms.Label LblSHlp;
        private System.Windows.Forms.Label LblApprovedHelp;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.TextBox TxtApprovedBy;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtRemarks;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtAppCode;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic C1flexData;
    }
}