namespace SWOT_MFG
{
    partial class FrmCellLeaderEvaluation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCellLeaderEvaluation));
            this.TbCntrl = new System.Windows.Forms.TabControl();
            this.TbAdd = new System.Windows.Forms.TabPage();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.C1flexEvaluation = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.DTPEnt = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.TxtAccyear = new System.Windows.Forms.TextBox();
            this.TxtEmpCode = new System.Windows.Forms.TextBox();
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
            this.TbCntrl.SuspendLayout();
            this.TbAdd.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.C1flexEvaluation)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.TbEdit.SuspendLayout();
            this.groupBox4.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxParticipants)).BeginInit();
            this.groupBox3.SuspendLayout();
            this.SuspendLayout();
            // 
            // TbCntrl
            // 
            this.TbCntrl.Controls.Add(this.TbAdd);
            this.TbCntrl.Controls.Add(this.TbEdit);
            this.TbCntrl.Dock = System.Windows.Forms.DockStyle.Fill;
            this.TbCntrl.Location = new System.Drawing.Point(0, 0);
            this.TbCntrl.Name = "TbCntrl";
            this.TbCntrl.SelectedIndex = 0;
            this.TbCntrl.Size = new System.Drawing.Size(944, 484);
            this.TbCntrl.TabIndex = 0;
            this.TbCntrl.SelectedIndexChanged += new System.EventHandler(this.TbCntrl_SelectedIndexChanged);
            // 
            // TbAdd
            // 
            this.TbAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbAdd.Controls.Add(this.BtnSubmit);
            this.TbAdd.Controls.Add(this.BtnCancel);
            this.TbAdd.Controls.Add(this.groupBox2);
            this.TbAdd.Controls.Add(this.groupBox1);
            this.TbAdd.Location = new System.Drawing.Point(4, 22);
            this.TbAdd.Name = "TbAdd";
            this.TbAdd.Padding = new System.Windows.Forms.Padding(3);
            this.TbAdd.Size = new System.Drawing.Size(936, 458);
            this.TbAdd.TabIndex = 0;
            this.TbAdd.Text = "Add";
            this.TbAdd.Click += new System.EventHandler(this.TbAdd_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(389, 413);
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
            this.BtnCancel.Location = new System.Drawing.Point(472, 413);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 25;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.C1flexEvaluation);
            this.groupBox2.Location = new System.Drawing.Point(6, 86);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(930, 312);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            this.groupBox2.Enter += new System.EventHandler(this.groupBox2_Enter);
            // 
            // C1flexEvaluation
            // 
            this.C1flexEvaluation.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictRows;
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
            this.C1flexEvaluation.Size = new System.Drawing.Size(924, 293);
            this.C1flexEvaluation.StyleInfo = resources.GetString("C1flexEvaluation.StyleInfo");
            this.C1flexEvaluation.TabIndex = 4;
            this.C1flexEvaluation.Tree.Column = 0;
            this.C1flexEvaluation.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.C1flexEvaluation.TreeColor = System.Drawing.Color.DarkGray;
            this.C1flexEvaluation.WordWrap = true;
            this.C1flexEvaluation.LeaveCell += new System.EventHandler(this.C1flexEvaluation_LeaveCell);
            this.C1flexEvaluation.EnterCell += new System.EventHandler(this.C1flexEvaluation_EnterCell);
            this.C1flexEvaluation.KeyPressEdit += new C1.Win.C1FlexGrid.KeyPressEditEventHandler(this.C1flexEvaluation_KeyPressEdit);
            this.C1flexEvaluation.TextChanged += new System.EventHandler(this.C1flexEvaluation_TextChanged);
            this.C1flexEvaluation.Click += new System.EventHandler(this.C1flexEvaluation_Click);
            this.C1flexEvaluation.Enter += new System.EventHandler(this.C1flexEvaluation_Enter);
            this.C1flexEvaluation.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.C1flexEvaluation_KeyPress);
            this.C1flexEvaluation.Validating += new System.ComponentModel.CancelEventHandler(this.C1flexEvaluation_Validating);
            this.C1flexEvaluation.Validated += new System.EventHandler(this.C1flexEvaluation_Validated);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.textBox1);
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
            this.groupBox1.Size = new System.Drawing.Size(930, 77);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // textBox1
            // 
            this.textBox1.Location = new System.Drawing.Point(415, 28);
            this.textBox1.MaxLength = 1;
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(100, 20);
            this.textBox1.TabIndex = 45;
            this.textBox1.Visible = false;
            this.textBox1.TextChanged += new System.EventHandler(this.textBox1_TextChanged);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(326, 49);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(48, 13);
            this.label8.TabIndex = 43;
            this.label8.Text = "Press F1";
            this.label8.Click += new System.EventHandler(this.label8_Click);
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Location = new System.Drawing.Point(76, 45);
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.Size = new System.Drawing.Size(244, 20);
            this.TxtEmployeeName.TabIndex = 42;
            this.TxtEmployeeName.TextChanged += new System.EventHandler(this.TxtEmployeeName_TextChanged);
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
            this.label3.Location = new System.Drawing.Point(13, 46);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(61, 15);
            this.label3.TabIndex = 41;
            this.label3.Text = "Operator :";
            this.label3.Click += new System.EventHandler(this.label3_Click);
            // 
            // DTPEnt
            // 
            this.DTPEnt.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTPEnt.Location = new System.Drawing.Point(757, 14);
            this.DTPEnt.Name = "DTPEnt";
            this.DTPEnt.Size = new System.Drawing.Size(103, 20);
            this.DTPEnt.TabIndex = 19;
            this.DTPEnt.ValueChanged += new System.EventHandler(this.DTPEnt_ValueChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(15, 17);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(59, 15);
            this.label2.TabIndex = 15;
            this.label2.Text = "Entry No :";
            this.label2.Click += new System.EventHandler(this.label2_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(657, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(95, 15);
            this.label1.TabIndex = 18;
            this.label1.Text = " Evalution Date :";
            this.label1.Click += new System.EventHandler(this.label1_Click);
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Enabled = false;
            this.TxtEntryNo.Location = new System.Drawing.Point(76, 15);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(142, 20);
            this.TxtEntryNo.TabIndex = 16;
            this.TxtEntryNo.TextChanged += new System.EventHandler(this.TxtEntryNo_TextChanged);
            // 
            // TxtAccyear
            // 
            this.TxtAccyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccyear.Location = new System.Drawing.Point(217, 15);
            this.TxtAccyear.Name = "TxtAccyear";
            this.TxtAccyear.ReadOnly = true;
            this.TxtAccyear.Size = new System.Drawing.Size(103, 20);
            this.TxtAccyear.TabIndex = 17;
            this.TxtAccyear.TextChanged += new System.EventHandler(this.TxtAccyear_TextChanged);
            // 
            // TxtEmpCode
            // 
            this.TxtEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpCode.Location = new System.Drawing.Point(76, 45);
            this.TxtEmpCode.Name = "TxtEmpCode";
            this.TxtEmpCode.Size = new System.Drawing.Size(244, 20);
            this.TxtEmpCode.TabIndex = 44;
            this.TxtEmpCode.TextChanged += new System.EventHandler(this.TxtEmpCode_TextChanged);
            // 
            // TbEdit
            // 
            this.TbEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbEdit.Controls.Add(this.groupBox4);
            this.TbEdit.Controls.Add(this.groupBox3);
            this.TbEdit.Location = new System.Drawing.Point(4, 22);
            this.TbEdit.Name = "TbEdit";
            this.TbEdit.Padding = new System.Windows.Forms.Padding(3);
            this.TbEdit.Size = new System.Drawing.Size(936, 458);
            this.TbEdit.TabIndex = 1;
            this.TbEdit.Text = "Edit";
            this.TbEdit.Click += new System.EventHandler(this.TbEdit_Click);
            // 
            // groupBox4
            // 
            this.groupBox4.Controls.Add(this.FlxParticipants);
            this.groupBox4.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox4.Location = new System.Drawing.Point(3, 77);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(930, 378);
            this.groupBox4.TabIndex = 1;
            this.groupBox4.TabStop = false;
            this.groupBox4.Enter += new System.EventHandler(this.groupBox4_Enter);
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
            this.FlxParticipants.Size = new System.Drawing.Size(924, 359);
            this.FlxParticipants.StyleInfo = resources.GetString("FlxParticipants.StyleInfo");
            this.FlxParticipants.TabIndex = 19760;
            this.FlxParticipants.Tag = "";
            this.FlxParticipants.Click += new System.EventHandler(this.FlxParticipants_Click);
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
            this.groupBox3.Size = new System.Drawing.Size(930, 74);
            this.groupBox3.TabIndex = 0;
            this.groupBox3.TabStop = false;
            this.groupBox3.Enter += new System.EventHandler(this.groupBox3_Enter);
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(660, 9);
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
            this.label10.Click += new System.EventHandler(this.label10_Click);
            // 
            // DTP2
            // 
            this.DTP2.CustomFormat = "dd/MMM/yyyy";
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP2.Location = new System.Drawing.Point(371, 45);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(106, 20);
            this.DTP2.TabIndex = 19765;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // BtnShow
            // 
            this.BtnShow.BackColor = System.Drawing.Color.White;
            this.BtnShow.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShow.BackgroundImage")));
            this.BtnShow.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShow.ForeColor = System.Drawing.Color.White;
            this.BtnShow.Location = new System.Drawing.Point(498, 9);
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
            this.LblTo.Click += new System.EventHandler(this.LblTo_Click);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(579, 9);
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
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Location = new System.Drawing.Point(202, 15);
            this.TxtSEntryNo.Name = "TxtSEntryNo";
            this.TxtSEntryNo.ReadOnly = true;
            this.TxtSEntryNo.Size = new System.Drawing.Size(238, 20);
            this.TxtSEntryNo.TabIndex = 19758;
            this.TxtSEntryNo.TextChanged += new System.EventHandler(this.TxtSEntryNo_TextChanged);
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
            this.LblFr.Click += new System.EventHandler(this.LblFr_Click);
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
            this.LblSHlp.Click += new System.EventHandler(this.LblSHlp_Click);
            // 
            // FrmCellLeaderEvaluation
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(944, 484);
            this.Controls.Add(this.TbCntrl);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCellLeaderEvaluation";
            this.Tag = "CellLeader Evaluation";
            this.Text = "Cell Leader Evaluation";
            this.Load += new System.EventHandler(this.FrmCellLeaderEvaluation_Load);
            this.TbCntrl.ResumeLayout(false);
            this.TbAdd.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.C1flexEvaluation)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.TbEdit.ResumeLayout(false);
            this.groupBox4.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxParticipants)).EndInit();
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCntrl;
        private System.Windows.Forms.TabPage TbAdd;
        private System.Windows.Forms.TabPage TbEdit;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox4;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.DateTimePicker DTPEnt;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.TextBox TxtAccyear;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private System.Windows.Forms.Label label3;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic C1flexEvaluation;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxParticipants;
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
        private System.Windows.Forms.TextBox TxtEmpCode;
        private System.Windows.Forms.TextBox textBox1;
    }
}