namespace SWOT_MFG
{
    partial class FrmTrainingExamEnrollment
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTrainingExamEnrollment));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.TbAdd = new System.Windows.Forms.TabPage();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.FlxEmployeeLevel = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtBatchno = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtProgramName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.DTPEnt = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtAccyear = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TbEdit = new System.Windows.Forms.TabPage();
            this.BtnGet = new System.Windows.Forms.Button();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.LblTo = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblFr = new System.Windows.Forms.Label();
            this.FlxParticipants = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblSHlp = new System.Windows.Forms.Label();
            this.TxtSEntryNo = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnShow = new System.Windows.Forms.Button();
            this.tabControl1.SuspendLayout();
            this.TbAdd.SuspendLayout();
            this.groupBox3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxEmployeeLevel)).BeginInit();
            this.groupBox2.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.TbEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxParticipants)).BeginInit();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.TbAdd);
            this.tabControl1.Controls.Add(this.TbEdit);
            this.tabControl1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tabControl1.Location = new System.Drawing.Point(0, 0);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(953, 456);
            this.tabControl1.TabIndex = 0;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // TbAdd
            // 
            this.TbAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.TbAdd.Controls.Add(this.groupBox3);
            this.TbAdd.Controls.Add(this.groupBox2);
            this.TbAdd.Controls.Add(this.groupBox1);
            this.TbAdd.Location = new System.Drawing.Point(4, 22);
            this.TbAdd.Name = "TbAdd";
            this.TbAdd.Padding = new System.Windows.Forms.Padding(3);
            this.TbAdd.Size = new System.Drawing.Size(945, 430);
            this.TbAdd.TabIndex = 0;
            this.TbAdd.Text = "Add";
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.FlxEmployeeLevel);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox3.Location = new System.Drawing.Point(3, 76);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(939, 297);
            this.groupBox3.TabIndex = 2;
            this.groupBox3.TabStop = false;
            // 
            // FlxEmployeeLevel
            // 
            this.FlxEmployeeLevel.BackColor = System.Drawing.Color.White;
            this.FlxEmployeeLevel.BackColorAlternate = System.Drawing.Color.LightGoldenrodYellow;
            this.FlxEmployeeLevel.BackColorBkg = System.Drawing.Color.Gainsboro;
            this.FlxEmployeeLevel.BackColorFixed = System.Drawing.Color.LightGray;
            this.FlxEmployeeLevel.BackColorSel = System.Drawing.Color.DarkSlateBlue;
            this.FlxEmployeeLevel.ColumnInfo = "10,1,0,0,0,95,Columns:";
            this.FlxEmployeeLevel.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxEmployeeLevel.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.FlxEmployeeLevel.ForeColor = System.Drawing.Color.DarkSlateBlue;
            this.FlxEmployeeLevel.ForeColorFixed = System.Drawing.Color.Black;
            this.FlxEmployeeLevel.ForeColorSel = System.Drawing.Color.GhostWhite;
            this.FlxEmployeeLevel.GridColor = System.Drawing.Color.Black;
            this.FlxEmployeeLevel.GridColorFixed = System.Drawing.Color.Black;
            this.FlxEmployeeLevel.Location = new System.Drawing.Point(3, 16);
            this.FlxEmployeeLevel.Name = "FlxEmployeeLevel";
            this.FlxEmployeeLevel.NodeClosedPicture = null;
            this.FlxEmployeeLevel.NodeOpenPicture = null;
            this.FlxEmployeeLevel.OutlineCol = -1;
            this.FlxEmployeeLevel.Size = new System.Drawing.Size(933, 278);
            this.FlxEmployeeLevel.StyleInfo = resources.GetString("FlxEmployeeLevel.StyleInfo");
            this.FlxEmployeeLevel.TabIndex = 2;
            this.FlxEmployeeLevel.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Controls.Add(this.BtnCancel);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.groupBox2.Location = new System.Drawing.Point(3, 373);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(939, 54);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(390, 15);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 26;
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
            this.BtnCancel.Location = new System.Drawing.Point(473, 15);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 27;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click_1);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.TxtBatchno);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.TxtProgramName);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.DTPEnt);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtAccyear);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(939, 73);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(843, 49);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(48, 13);
            this.label6.TabIndex = 19772;
            this.label6.Text = "Press F1";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(355, 44);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(48, 13);
            this.label5.TabIndex = 19771;
            this.label5.Text = "Press F1";
            // 
            // TxtBatchno
            // 
            this.TxtBatchno.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtBatchno.Location = new System.Drawing.Point(664, 45);
            this.TxtBatchno.Name = "TxtBatchno";
            this.TxtBatchno.Size = new System.Drawing.Size(176, 20);
            this.TxtBatchno.TabIndex = 28;
            this.TxtBatchno.DoubleClick += new System.EventHandler(this.TxtBatchno_DoubleClick);
            this.TxtBatchno.Enter += new System.EventHandler(this.TxtBatchno_Enter);
            this.TxtBatchno.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtBatchno_KeyDown);
            this.TxtBatchno.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtBatchno_KeyPress);
            this.TxtBatchno.Leave += new System.EventHandler(this.TxtBatchno_Leave);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(598, 46);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(63, 15);
            this.label4.TabIndex = 27;
            this.label4.Text = "Batch No :";
            // 
            // TxtProgramName
            // 
            this.TxtProgramName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProgramName.Location = new System.Drawing.Point(107, 40);
            this.TxtProgramName.Name = "TxtProgramName";
            this.TxtProgramName.Size = new System.Drawing.Size(244, 20);
            this.TxtProgramName.TabIndex = 26;
            this.TxtProgramName.DoubleClick += new System.EventHandler(this.TxtProgramName_DoubleClick);
            this.TxtProgramName.Enter += new System.EventHandler(this.TxtProgramName_Enter);
            this.TxtProgramName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProgramName_KeyDown);
            this.TxtProgramName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProgramName_KeyPress);
            this.TxtProgramName.Leave += new System.EventHandler(this.TxtProgramName_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(6, 40);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(98, 15);
            this.label3.TabIndex = 25;
            this.label3.Text = "Program Name :";
            // 
            // DTPEnt
            // 
            this.DTPEnt.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTPEnt.Location = new System.Drawing.Point(665, 17);
            this.DTPEnt.Name = "DTPEnt";
            this.DTPEnt.Size = new System.Drawing.Size(103, 20);
            this.DTPEnt.TabIndex = 24;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(622, 19);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(39, 15);
            this.label1.TabIndex = 23;
            this.label1.Text = "Date :";
            // 
            // TxtAccyear
            // 
            this.TxtAccyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccyear.Location = new System.Drawing.Point(248, 13);
            this.TxtAccyear.Name = "TxtAccyear";
            this.TxtAccyear.ReadOnly = true;
            this.TxtAccyear.Size = new System.Drawing.Size(103, 20);
            this.TxtAccyear.TabIndex = 22;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Enabled = false;
            this.TxtEntryNo.Location = new System.Drawing.Point(107, 13);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(142, 20);
            this.TxtEntryNo.TabIndex = 21;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(45, 13);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(59, 15);
            this.label2.TabIndex = 20;
            this.label2.Text = "Entry No :";
            // 
            // TbEdit
            // 
            this.TbEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.TbEdit.Controls.Add(this.BtnGet);
            this.TbEdit.Controls.Add(this.DTP2);
            this.TbEdit.Controls.Add(this.LblTo);
            this.TbEdit.Controls.Add(this.DTP1);
            this.TbEdit.Controls.Add(this.LblFr);
            this.TbEdit.Controls.Add(this.FlxParticipants);
            this.TbEdit.Controls.Add(this.LblSHlp);
            this.TbEdit.Controls.Add(this.TxtSEntryNo);
            this.TbEdit.Controls.Add(this.label10);
            this.TbEdit.Controls.Add(this.button1);
            this.TbEdit.Controls.Add(this.BtnShow);
            this.TbEdit.Location = new System.Drawing.Point(4, 22);
            this.TbEdit.Name = "TbEdit";
            this.TbEdit.Padding = new System.Windows.Forms.Padding(3);
            this.TbEdit.Size = new System.Drawing.Size(945, 430);
            this.TbEdit.TabIndex = 1;
            this.TbEdit.Text = "Edit";
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(696, 11);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 19778;
            this.BtnGet.Text = "&Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // DTP2
            // 
            this.DTP2.CustomFormat = "dd/MMM/yyyy";
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP2.Location = new System.Drawing.Point(449, 44);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(106, 20);
            this.DTP2.TabIndex = 19776;
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(417, 45);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(30, 15);
            this.LblTo.TabIndex = 19777;
            this.LblTo.Text = "To : ";
            // 
            // DTP1
            // 
            this.DTP1.CustomFormat = "dd/MMM/yyyy";
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP1.Location = new System.Drawing.Point(238, 43);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(106, 20);
            this.DTP1.TabIndex = 19774;
            // 
            // LblFr
            // 
            this.LblFr.AutoSize = true;
            this.LblFr.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFr.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFr.Location = new System.Drawing.Point(190, 45);
            this.LblFr.Name = "LblFr";
            this.LblFr.Size = new System.Drawing.Size(45, 15);
            this.LblFr.TabIndex = 19775;
            this.LblFr.Text = "From : ";
            // 
            // FlxParticipants
            // 
            this.FlxParticipants.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Both;
            this.FlxParticipants.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlxParticipants.ColumnInfo = resources.GetString("FlxParticipants.ColumnInfo");
            this.FlxParticipants.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxParticipants.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxParticipants.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxParticipants.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxParticipants.Location = new System.Drawing.Point(45, 85);
            this.FlxParticipants.Name = "FlxParticipants";
            this.FlxParticipants.Rows.Count = 2;
            this.FlxParticipants.Rows.DefaultSize = 20;
            this.FlxParticipants.Rows.MaxSize = 40;
            this.FlxParticipants.Rows.MinSize = 20;
            this.FlxParticipants.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlxParticipants.ShowCursor = true;
            this.FlxParticipants.Size = new System.Drawing.Size(855, 315);
            this.FlxParticipants.StyleInfo = resources.GetString("FlxParticipants.StyleInfo");
            this.FlxParticipants.TabIndex = 19771;
            this.FlxParticipants.Tag = "";
            this.FlxParticipants.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxParticipants_MouseClick);
            // 
            // LblSHlp
            // 
            this.LblSHlp.AutoSize = true;
            this.LblSHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblSHlp.Location = new System.Drawing.Point(480, 21);
            this.LblSHlp.Name = "LblSHlp";
            this.LblSHlp.Size = new System.Drawing.Size(48, 13);
            this.LblSHlp.TabIndex = 19770;
            this.LblSHlp.Text = "Press F1";
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Location = new System.Drawing.Point(238, 17);
            this.TxtSEntryNo.Name = "TxtSEntryNo";
            this.TxtSEntryNo.ReadOnly = true;
            this.TxtSEntryNo.Size = new System.Drawing.Size(238, 20);
            this.TxtSEntryNo.TabIndex = 19769;
            this.TxtSEntryNo.DoubleClick += new System.EventHandler(this.TxtSEntryNo_DoubleClick);
            this.TxtSEntryNo.Enter += new System.EventHandler(this.TxtSEntryNo_Enter);
            this.TxtSEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEntryNo_KeyDown);
            this.TxtSEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEntryNo_KeyPress);
            this.TxtSEntryNo.Leave += new System.EventHandler(this.TxtSEntryNo_Leave);
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(174, 18);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(59, 15);
            this.label10.TabIndex = 19768;
            this.label10.Text = "Entry No :";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(615, 11);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 19773;
            this.button1.Text = "C&lear";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnShow
            // 
            this.BtnShow.BackColor = System.Drawing.Color.White;
            this.BtnShow.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShow.BackgroundImage")));
            this.BtnShow.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShow.ForeColor = System.Drawing.Color.White;
            this.BtnShow.Location = new System.Drawing.Point(534, 11);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(75, 30);
            this.BtnShow.TabIndex = 19772;
            this.BtnShow.Text = "&All";
            this.BtnShow.UseVisualStyleBackColor = false;
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // FrmTrainingExamEnrollment
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.ClientSize = new System.Drawing.Size(953, 456);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTrainingExamEnrollment";
            this.Text = "Training Exam Enrollment";
            this.Load += new System.EventHandler(this.FrmTrainingExamEnrollment_Load);
            this.tabControl1.ResumeLayout(false);
            this.TbAdd.ResumeLayout(false);
            this.groupBox3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxEmployeeLevel)).EndInit();
            this.groupBox2.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.TbEdit.ResumeLayout(false);
            this.TbEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxParticipants)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage TbAdd;
        private System.Windows.Forms.TabPage TbEdit;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.DateTimePicker DTPEnt;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtAccyear;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtBatchno;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtProgramName;
        private System.Windows.Forms.Label label3;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxEmployeeLevel;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblFr;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxParticipants;
        private System.Windows.Forms.Label LblSHlp;
        private System.Windows.Forms.TextBox TxtSEntryNo;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnShow;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
    }
}