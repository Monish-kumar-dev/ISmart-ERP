namespace SWOT_MFG
{
    partial class NestingTrans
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(NestingTrans));
            this.GrdInv = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GrdBlank = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TabCntrl = new System.Windows.Forms.TabControl();
            this.TabPg1 = new System.Windows.Forms.TabPage();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtFilePath = new System.Windows.Forms.TextBox();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.BtnBrowse = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtEntryDt = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TabPg2 = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.BtnGet = new System.Windows.Forms.Button();
            this.TxtEntrySno = new System.Windows.Forms.TextBox();
            this.GrdNestEdit = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.label4 = new System.Windows.Forms.Label();
            this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdBlank)).BeginInit();
            this.TabCntrl.SuspendLayout();
            this.TabPg1.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.groupBox4.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.TabPg2.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdNestEdit)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdInv
            // 
            this.GrdInv.AllowAddNew = true;
            this.GrdInv.AllowEditing = false;
            this.GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdInv.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdInv.ColumnInfo = resources.GetString("GrdInv.ColumnInfo");
            this.GrdInv.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdInv.Location = new System.Drawing.Point(35, 16);
            this.GrdInv.Name = "GrdInv";
            this.GrdInv.Rows.Count = 1;
            this.GrdInv.Rows.DefaultSize = 20;
            this.GrdInv.Size = new System.Drawing.Size(684, 151);
            this.GrdInv.StyleInfo = resources.GetString("GrdInv.StyleInfo");
            this.GrdInv.TabIndex = 383;
            this.GrdInv.Tree.Column = 4;
            this.GrdInv.Tree.LineStyle = System.Drawing.Drawing2D.DashStyle.Solid;
            // 
            // GrdBlank
            // 
            this.GrdBlank.AllowAddNew = true;
            this.GrdBlank.AllowEditing = false;
            this.GrdBlank.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdBlank.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdBlank.ColumnInfo = resources.GetString("GrdBlank.ColumnInfo");
            this.GrdBlank.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdBlank.Location = new System.Drawing.Point(32, 16);
            this.GrdBlank.Name = "GrdBlank";
            this.GrdBlank.Rows.Count = 1;
            this.GrdBlank.Rows.DefaultSize = 20;
            this.GrdBlank.Size = new System.Drawing.Size(684, 143);
            this.GrdBlank.StyleInfo = resources.GetString("GrdBlank.StyleInfo");
            this.GrdBlank.TabIndex = 441;
            this.GrdBlank.Tree.Column = 4;
            this.GrdBlank.Tree.LineStyle = System.Drawing.Drawing2D.DashStyle.Solid;
            // 
            // TabCntrl
            // 
            this.TabCntrl.Controls.Add(this.TabPg1);
            this.TabCntrl.Controls.Add(this.TabPg2);
            this.TabCntrl.Dock = System.Windows.Forms.DockStyle.Fill;
            this.TabCntrl.Location = new System.Drawing.Point(0, 0);
            this.TabCntrl.Name = "TabCntrl";
            this.TabCntrl.SelectedIndex = 0;
            this.TabCntrl.Size = new System.Drawing.Size(767, 486);
            this.TabCntrl.TabIndex = 444;
            this.TabCntrl.SelectedIndexChanged += new System.EventHandler(this.TabCntrl_SelectedIndexChanged);
            // 
            // TabPg1
            // 
            this.TabPg1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TabPg1.Controls.Add(this.groupBox3);
            this.TabPg1.Controls.Add(this.groupBox4);
            this.TabPg1.Controls.Add(this.BtnCancel);
            this.TabPg1.Controls.Add(this.BtnSubmit);
            this.TabPg1.Controls.Add(this.groupBox1);
            this.TabPg1.Location = new System.Drawing.Point(4, 22);
            this.TabPg1.Name = "TabPg1";
            this.TabPg1.Padding = new System.Windows.Forms.Padding(3);
            this.TabPg1.Size = new System.Drawing.Size(759, 460);
            this.TabPg1.TabIndex = 0;
            this.TabPg1.Text = "Add";
            this.TabPg1.Click += new System.EventHandler(this.tabPage1_Click);
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.GrdInv);
            this.groupBox3.ForeColor = System.Drawing.Color.Blue;
            this.groupBox3.Location = new System.Drawing.Point(8, 77);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(751, 172);
            this.groupBox3.TabIndex = 447;
            this.groupBox3.TabStop = false;
            this.groupBox3.Text = "Profile Information";
            // 
            // groupBox4
            // 
            this.groupBox4.Controls.Add(this.GrdBlank);
            this.groupBox4.ForeColor = System.Drawing.Color.Blue;
            this.groupBox4.Location = new System.Drawing.Point(11, 249);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(748, 164);
            this.groupBox4.TabIndex = 448;
            this.groupBox4.TabStop = false;
            this.groupBox4.Text = "Blank Information";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.BtnCancel.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnCancel.ForeColor = System.Drawing.Color.Blue;
            this.BtnCancel.Location = new System.Drawing.Point(377, 424);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 23);
            this.BtnCancel.TabIndex = 446;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.BtnSubmit.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnSubmit.ForeColor = System.Drawing.Color.Blue;
            this.BtnSubmit.Location = new System.Drawing.Point(287, 424);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 23);
            this.BtnSubmit.TabIndex = 445;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.TxtFilePath);
            this.groupBox1.Controls.Add(this.TxtLocName);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Controls.Add(this.BtnBrowse);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.TxtEntryDt);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Location = new System.Drawing.Point(6, 1);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(750, 70);
            this.groupBox1.TabIndex = 444;
            this.groupBox1.TabStop = false;
            // 
            // TxtFilePath
            // 
            this.TxtFilePath.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFilePath.Enabled = false;
            this.TxtFilePath.Location = new System.Drawing.Point(453, 21);
            this.TxtFilePath.Name = "TxtFilePath";
            this.TxtFilePath.Size = new System.Drawing.Size(74, 20);
            this.TxtFilePath.TabIndex = 449;
            this.TxtFilePath.Visible = false;
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.Gainsboro;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Enabled = false;
            this.TxtLocName.Location = new System.Drawing.Point(184, 12);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.Size = new System.Drawing.Size(171, 20);
            this.TxtLocName.TabIndex = 448;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(1, 16);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(82, 13);
            this.label5.TabIndex = 447;
            this.label5.Text = "Location Code :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.FloralWhite;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Location = new System.Drawing.Point(92, 12);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(93, 20);
            this.TxtLocationCode.TabIndex = 446;
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // BtnBrowse
            // 
            this.BtnBrowse.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.BtnBrowse.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnBrowse.ForeColor = System.Drawing.Color.Blue;
            this.BtnBrowse.Location = new System.Drawing.Point(550, 18);
            this.BtnBrowse.Name = "BtnBrowse";
            this.BtnBrowse.Size = new System.Drawing.Size(75, 23);
            this.BtnBrowse.TabIndex = 445;
            this.BtnBrowse.Text = "&Browse";
            this.BtnBrowse.UseVisualStyleBackColor = false;
            this.BtnBrowse.Click += new System.EventHandler(this.BtnBrowse_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(29, 46);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(54, 13);
            this.label3.TabIndex = 444;
            this.label3.Text = "Entry No :";
            // 
            // TxtEntryDt
            // 
            this.TxtEntryDt.BackColor = System.Drawing.Color.Gainsboro;
            this.TxtEntryDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryDt.Enabled = false;
            this.TxtEntryDt.Location = new System.Drawing.Point(184, 43);
            this.TxtEntryDt.Name = "TxtEntryDt";
            this.TxtEntryDt.Size = new System.Drawing.Size(90, 20);
            this.TxtEntryDt.TabIndex = 443;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BackColor = System.Drawing.Color.Gainsboro;
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Enabled = false;
            this.TxtEntryNo.Location = new System.Drawing.Point(92, 43);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.Size = new System.Drawing.Size(93, 20);
            this.TxtEntryNo.TabIndex = 442;
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.ForeColor = System.Drawing.Color.Blue;
            this.BtnProcess.Location = new System.Drawing.Point(633, 18);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 23);
            this.BtnProcess.TabIndex = 441;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click_1);
            // 
            // TabPg2
            // 
            this.TabPg2.Controls.Add(this.groupBox2);
            this.TabPg2.Location = new System.Drawing.Point(4, 22);
            this.TabPg2.Name = "TabPg2";
            this.TabPg2.Padding = new System.Windows.Forms.Padding(3);
            this.TabPg2.Size = new System.Drawing.Size(759, 460);
            this.TabPg2.TabIndex = 1;
            this.TabPg2.Text = "Edit";
            this.TabPg2.UseVisualStyleBackColor = true;
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.BtnGet);
            this.groupBox2.Controls.Add(this.TxtEntrySno);
            this.groupBox2.Controls.Add(this.GrdNestEdit);
            this.groupBox2.Controls.Add(this.BtnShowAll);
            this.groupBox2.Controls.Add(this.label4);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(3, 3);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(753, 454);
            this.groupBox2.TabIndex = 445;
            this.groupBox2.TabStop = false;
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.BtnGet.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnGet.ForeColor = System.Drawing.Color.Blue;
            this.BtnGet.Location = new System.Drawing.Point(489, 18);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 23);
            this.BtnGet.TabIndex = 6672;
            this.BtnGet.Text = "&Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // TxtEntrySno
            // 
            this.TxtEntrySno.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntrySno.Location = new System.Drawing.Point(188, 21);
            this.TxtEntrySno.Name = "TxtEntrySno";
            this.TxtEntrySno.Size = new System.Drawing.Size(115, 20);
            this.TxtEntrySno.TabIndex = 6671;
            this.TxtEntrySno.DoubleClick += new System.EventHandler(this.TxtEntrySno_DoubleClick);
            this.TxtEntrySno.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEntrySno_KeyDown);
            this.TxtEntrySno.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEntrySno_KeyPress);
            // 
            // GrdNestEdit
            // 
            this.GrdNestEdit.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdNestEdit.AutoGenerateColumns = false;
            this.GrdNestEdit.ColumnInfo = resources.GetString("GrdNestEdit.ColumnInfo");
            this.GrdNestEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdNestEdit.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdNestEdit.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdNestEdit.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdNestEdit.Location = new System.Drawing.Point(16, 47);
            this.GrdNestEdit.Name = "GrdNestEdit";
            this.GrdNestEdit.Rows.Count = 2;
            this.GrdNestEdit.Rows.DefaultSize = 20;
            this.GrdNestEdit.Size = new System.Drawing.Size(718, 383);
            this.GrdNestEdit.StyleInfo = resources.GetString("GrdNestEdit.StyleInfo");
            this.GrdNestEdit.TabIndex = 6670;
            this.GrdNestEdit.TabStop = false;
            this.GrdNestEdit.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdSupplierPO_MouseClick);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.BtnShowAll.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnShowAll.ForeColor = System.Drawing.Color.Blue;
            this.BtnShowAll.Location = new System.Drawing.Point(576, 18);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 23);
            this.BtnShowAll.TabIndex = 445;
            this.BtnShowAll.Text = "&ShowAll";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(128, 24);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(54, 13);
            this.label4.TabIndex = 444;
            this.label4.Text = "Entry No :";
            // 
            // openFileDialog1
            // 
            this.openFileDialog1.FileName = "openFileDialog1";
            // 
            // NestingTrans
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(767, 486);
            this.Controls.Add(this.TabCntrl);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "NestingTrans";
            this.Text = "Nesting Transction";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.NestingTrans_FormClosing);
            this.Load += new System.EventHandler(this.htmlForm_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdBlank)).EndInit();
            this.TabCntrl.ResumeLayout(false);
            this.TabPg1.ResumeLayout(false);
            this.groupBox3.ResumeLayout(false);
            this.groupBox4.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.TabPg2.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdNestEdit)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GrdInv;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdBlank;
        private System.Windows.Forms.TabControl TabCntrl;
        private System.Windows.Forms.TabPage TabPg1;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TabPage TabPg2;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnBrowse;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtEntryDt;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.TextBox TxtFilePath;
        private System.Windows.Forms.OpenFileDialog openFileDialog1;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdNestEdit;
        private System.Windows.Forms.TextBox TxtEntrySno;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.GroupBox groupBox4;
    }
}