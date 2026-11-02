namespace SWOT_MFG
{
    partial class FrmLevelExamEnrollment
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLevelExamEnrollment));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.DTPEnt = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtAccyear = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxEmployeeLevel = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.TbAdd = new System.Windows.Forms.TabPage();
            this.TbEdit = new System.Windows.Forms.TabPage();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.LblTo = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblFr = new System.Windows.Forms.Label();
            this.FlxParticipants = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblSHlp = new System.Windows.Forms.Label();
            this.TxtSEntryNo = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnGet = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnShow = new System.Windows.Forms.Button();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxEmployeeLevel)).BeginInit();
            this.tabControl1.SuspendLayout();
            this.TbAdd.SuspendLayout();
            this.TbEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxParticipants)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.groupBox1.Controls.Add(this.DTPEnt);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtAccyear);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(948, 63);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // DTPEnt
            // 
            this.DTPEnt.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTPEnt.Location = new System.Drawing.Point(680, 25);
            this.DTPEnt.Name = "DTPEnt";
            this.DTPEnt.Size = new System.Drawing.Size(103, 20);
            this.DTPEnt.TabIndex = 19;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(581, 25);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(101, 15);
            this.label1.TabIndex = 18;
            this.label1.Text = " Evalution Date :  ";
            // 
            // TxtAccyear
            // 
            this.TxtAccyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccyear.Location = new System.Drawing.Point(256, 24);
            this.TxtAccyear.Name = "TxtAccyear";
            this.TxtAccyear.ReadOnly = true;
            this.TxtAccyear.Size = new System.Drawing.Size(103, 20);
            this.TxtAccyear.TabIndex = 17;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Enabled = false;
            this.TxtEntryNo.Location = new System.Drawing.Point(115, 24);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(142, 20);
            this.TxtEntryNo.TabIndex = 16;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(52, 25);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(59, 15);
            this.label2.TabIndex = 15;
            this.label2.Text = "Entry No :";
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.groupBox2.Controls.Add(this.FlxEmployeeLevel);
            this.groupBox2.Location = new System.Drawing.Point(2, 66);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(958, 361);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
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
            this.FlxEmployeeLevel.Size = new System.Drawing.Size(952, 342);
            this.FlxEmployeeLevel.StyleInfo = resources.GetString("FlxEmployeeLevel.StyleInfo");
            this.FlxEmployeeLevel.TabIndex = 1;
            this.FlxEmployeeLevel.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.TbAdd);
            this.tabControl1.Controls.Add(this.TbEdit);
            this.tabControl1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tabControl1.Location = new System.Drawing.Point(0, 0);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(962, 499);
            this.tabControl1.TabIndex = 0;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // TbAdd
            // 
            this.TbAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.TbAdd.Controls.Add(this.BtnSubmit);
            this.TbAdd.Controls.Add(this.BtnCancel);
            this.TbAdd.Controls.Add(this.groupBox2);
            this.TbAdd.Controls.Add(this.groupBox1);
            this.TbAdd.Location = new System.Drawing.Point(4, 22);
            this.TbAdd.Name = "TbAdd";
            this.TbAdd.Padding = new System.Windows.Forms.Padding(3);
            this.TbAdd.Size = new System.Drawing.Size(954, 473);
            this.TbAdd.TabIndex = 0;
            this.TbAdd.Text = "Add";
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
            this.TbEdit.Size = new System.Drawing.Size(954, 473);
            this.TbEdit.TabIndex = 1;
            this.TbEdit.Text = "Edit";
            // 
            // DTP2
            // 
            this.DTP2.CustomFormat = "dd/MMM/yyyy";
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP2.Location = new System.Drawing.Point(454, 49);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(106, 20);
            this.DTP2.TabIndex = 19765;
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(422, 50);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(30, 15);
            this.LblTo.TabIndex = 19766;
            this.LblTo.Text = "To : ";
            // 
            // DTP1
            // 
            this.DTP1.CustomFormat = "dd/MMM/yyyy";
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP1.Location = new System.Drawing.Point(243, 48);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(106, 20);
            this.DTP1.TabIndex = 19763;
            // 
            // LblFr
            // 
            this.LblFr.AutoSize = true;
            this.LblFr.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFr.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFr.Location = new System.Drawing.Point(195, 50);
            this.LblFr.Name = "LblFr";
            this.LblFr.Size = new System.Drawing.Size(45, 15);
            this.LblFr.TabIndex = 19764;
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
            this.FlxParticipants.Location = new System.Drawing.Point(224, 91);
            this.FlxParticipants.Name = "FlxParticipants";
            this.FlxParticipants.Rows.Count = 2;
            this.FlxParticipants.Rows.DefaultSize = 20;
            this.FlxParticipants.Rows.MaxSize = 40;
            this.FlxParticipants.Rows.MinSize = 20;
            this.FlxParticipants.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlxParticipants.ShowCursor = true;
            this.FlxParticipants.Size = new System.Drawing.Size(507, 364);
            this.FlxParticipants.StyleInfo = resources.GetString("FlxParticipants.StyleInfo");
            this.FlxParticipants.TabIndex = 19760;
            this.FlxParticipants.Tag = "";
            this.FlxParticipants.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxParticipants_MouseClick);
            // 
            // LblSHlp
            // 
            this.LblSHlp.AutoSize = true;
            this.LblSHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblSHlp.Location = new System.Drawing.Point(485, 26);
            this.LblSHlp.Name = "LblSHlp";
            this.LblSHlp.Size = new System.Drawing.Size(48, 13);
            this.LblSHlp.TabIndex = 19759;
            this.LblSHlp.Text = "Press F1";
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Location = new System.Drawing.Point(243, 22);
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
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(179, 23);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(59, 15);
            this.label10.TabIndex = 19757;
            this.label10.Text = "Entry No :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(398, 434);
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
            this.BtnCancel.Location = new System.Drawing.Point(481, 434);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 25;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(701, 16);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 19767;
            this.BtnGet.Text = "&Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(620, 16);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 19762;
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
            this.BtnShow.Location = new System.Drawing.Point(539, 16);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(75, 30);
            this.BtnShow.TabIndex = 19761;
            this.BtnShow.Text = "&All";
            this.BtnShow.UseVisualStyleBackColor = false;
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // FrmLevelExamEnrollment
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(962, 499);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmLevelExamEnrollment";
            this.Tag = "Level Exam Enrollment";
            this.Text = "Level Exam Enrollment";
            this.Load += new System.EventHandler(this.FrmLevelExamEnrollment_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxEmployeeLevel)).EndInit();
            this.tabControl1.ResumeLayout(false);
            this.TbAdd.ResumeLayout(false);
            this.TbEdit.ResumeLayout(false);
            this.TbEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxParticipants)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxEmployeeLevel;
        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage TbAdd;
        private System.Windows.Forms.TabPage TbEdit;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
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
        private System.Windows.Forms.DateTimePicker DTPEnt;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtAccyear;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Label label2;
    }
}