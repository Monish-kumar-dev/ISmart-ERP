namespace SWOT_MFG
{
    partial class FrmIAssesmentConFactors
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmIAssesmentConFactors));
            this.tabfactor = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.Dtp1 = new System.Windows.Forms.DateTimePicker();
            this.lbldate = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtEntryDt = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.Btnsubmit = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.FlxGrdCustItemMap = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Edit = new System.Windows.Forms.TabPage();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.Txtentry = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.Btnshowall = new System.Windows.Forms.Button();
            this.BtnGet = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxFactorEdit = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.tabfactor.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox4.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdCustItemMap)).BeginInit();
            this.Edit.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxFactorEdit)).BeginInit();
            this.SuspendLayout();
            // 
            // tabfactor
            // 
            this.tabfactor.Controls.Add(this.Add);
            this.tabfactor.Controls.Add(this.Edit);
            this.tabfactor.Location = new System.Drawing.Point(3, 0);
            this.tabfactor.Name = "tabfactor";
            this.tabfactor.SelectedIndex = 0;
            this.tabfactor.Size = new System.Drawing.Size(714, 383);
            this.tabfactor.TabIndex = 0;
            this.tabfactor.SelectedIndexChanged += new System.EventHandler(this.tabfactor_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.groupBox4);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.Btnsubmit);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(706, 357);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox4
            // 
            this.groupBox4.Controls.Add(this.Dtp1);
            this.groupBox4.Controls.Add(this.lbldate);
            this.groupBox4.Controls.Add(this.label3);
            this.groupBox4.Controls.Add(this.label2);
            this.groupBox4.Controls.Add(this.TxtEntryDt);
            this.groupBox4.Controls.Add(this.TxtEntryNo);
            this.groupBox4.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox4.Location = new System.Drawing.Point(3, 3);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(700, 72);
            this.groupBox4.TabIndex = 7;
            this.groupBox4.TabStop = false;
            // 
            // Dtp1
            // 
            this.Dtp1.Location = new System.Drawing.Point(395, 21);
            this.Dtp1.Name = "Dtp1";
            this.Dtp1.Size = new System.Drawing.Size(21, 20);
            this.Dtp1.TabIndex = 98;
            // 
            // lbldate
            // 
            this.lbldate.AutoSize = true;
            this.lbldate.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lbldate.Cursor = System.Windows.Forms.Cursors.Default;
            this.lbldate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbldate.ForeColor = System.Drawing.Color.Blue;
            this.lbldate.Location = new System.Drawing.Point(425, 25);
            this.lbldate.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.lbldate.Name = "lbldate";
            this.lbldate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.lbldate.Size = new System.Drawing.Size(83, 15);
            this.lbldate.TabIndex = 97;
            this.lbldate.Text = "(dd/mm/yyyy)";
            this.lbldate.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label3.Cursor = System.Windows.Forms.Cursors.Default;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Black;
            this.label3.Location = new System.Drawing.Point(239, 24);
            this.label3.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label3.Name = "label3";
            this.label3.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label3.Size = new System.Drawing.Size(76, 16);
            this.label3.TabIndex = 95;
            this.label3.Text = "Entry Date :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(35, 24);
            this.label2.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(65, 16);
            this.label2.TabIndex = 94;
            this.label2.Text = "Entry No :";
            // 
            // TxtEntryDt
            // 
            this.TxtEntryDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryDt.Location = new System.Drawing.Point(317, 21);
            this.TxtEntryDt.Name = "TxtEntryDt";
            this.TxtEntryDt.Size = new System.Drawing.Size(100, 21);
            this.TxtEntryDt.TabIndex = 8;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryNo.Location = new System.Drawing.Point(102, 21);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.Size = new System.Drawing.Size(129, 21);
            this.TxtEntryNo.TabIndex = 7;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(323, 316);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 6;
            this.BtnCancel.Text = "Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click_1);
            // 
            // Btnsubmit
            // 
            this.Btnsubmit.BackColor = System.Drawing.Color.White;
            this.Btnsubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnsubmit.BackgroundImage")));
            this.Btnsubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnsubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnsubmit.ForeColor = System.Drawing.Color.White;
            this.Btnsubmit.Location = new System.Drawing.Point(216, 315);
            this.Btnsubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Btnsubmit.Name = "Btnsubmit";
            this.Btnsubmit.Size = new System.Drawing.Size(100, 34);
            this.Btnsubmit.TabIndex = 5;
            this.Btnsubmit.Text = "&Submit";
            this.Btnsubmit.UseVisualStyleBackColor = false;
            this.Btnsubmit.Click += new System.EventHandler(this.Btnsubmit_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.FlxGrdCustItemMap);
            this.groupBox1.Location = new System.Drawing.Point(6, 84);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(674, 242);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // FlxGrdCustItemMap
            // 
            this.FlxGrdCustItemMap.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlxGrdCustItemMap.BackColor = System.Drawing.Color.LightGray;
            this.FlxGrdCustItemMap.ColumnInfo = resources.GetString("FlxGrdCustItemMap.ColumnInfo");
            this.FlxGrdCustItemMap.Font = new System.Drawing.Font("Calibri", 9F);
            this.FlxGrdCustItemMap.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdCustItemMap.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdCustItemMap.Location = new System.Drawing.Point(6, 19);
            this.FlxGrdCustItemMap.Name = "FlxGrdCustItemMap";
            this.FlxGrdCustItemMap.Rows.Count = 2;
            this.FlxGrdCustItemMap.Rows.DefaultSize = 21;
            this.FlxGrdCustItemMap.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlxGrdCustItemMap.ShowCursor = true;
            this.FlxGrdCustItemMap.Size = new System.Drawing.Size(688, 194);
            this.FlxGrdCustItemMap.StyleInfo = resources.GetString("FlxGrdCustItemMap.StyleInfo");
            this.FlxGrdCustItemMap.TabIndex = 2;
            this.FlxGrdCustItemMap.Tag = "SO";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.groupBox3);
            this.Edit.Controls.Add(this.groupBox2);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(706, 357);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // groupBox3
            // 
            this.groupBox3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox3.Controls.Add(this.Txtentry);
            this.groupBox3.Controls.Add(this.label1);
            this.groupBox3.Controls.Add(this.Btnshowall);
            this.groupBox3.Controls.Add(this.BtnGet);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox3.Location = new System.Drawing.Point(3, 3);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(700, 65);
            this.groupBox3.TabIndex = 59;
            this.groupBox3.TabStop = false;
            // 
            // Txtentry
            // 
            this.Txtentry.Location = new System.Drawing.Point(110, 19);
            this.Txtentry.Name = "Txtentry";
            this.Txtentry.Size = new System.Drawing.Size(100, 20);
            this.Txtentry.TabIndex = 58;
            this.Txtentry.DoubleClick += new System.EventHandler(this.Txtentry_DoubleClick);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(47, 21);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(62, 16);
            this.label1.TabIndex = 57;
            this.label1.Text = "EntryNo :";
            // 
            // Btnshowall
            // 
            this.Btnshowall.BackColor = System.Drawing.Color.White;
            this.Btnshowall.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnshowall.BackgroundImage")));
            this.Btnshowall.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnshowall.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnshowall.ForeColor = System.Drawing.Color.White;
            this.Btnshowall.Location = new System.Drawing.Point(492, 18);
            this.Btnshowall.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Btnshowall.Name = "Btnshowall";
            this.Btnshowall.Size = new System.Drawing.Size(100, 34);
            this.Btnshowall.TabIndex = 7;
            this.Btnshowall.Text = "ShowAll";
            this.Btnshowall.UseVisualStyleBackColor = false;
            this.Btnshowall.Click += new System.EventHandler(this.Btnshowall_Click);
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(386, 18);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(100, 34);
            this.BtnGet.TabIndex = 6;
            this.BtnGet.Text = "Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.FlxFactorEdit);
            this.groupBox2.Location = new System.Drawing.Point(3, 74);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(685, 257);
            this.groupBox2.TabIndex = 56;
            this.groupBox2.TabStop = false;
            // 
            // FlxFactorEdit
            // 
            this.FlxFactorEdit.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Rows;
            this.FlxFactorEdit.AutoGenerateColumns = false;
            this.FlxFactorEdit.ColumnInfo = resources.GetString("FlxFactorEdit.ColumnInfo");
            this.FlxFactorEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxFactorEdit.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxFactorEdit.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxFactorEdit.Location = new System.Drawing.Point(27, 19);
            this.FlxFactorEdit.Name = "FlxFactorEdit";
            this.FlxFactorEdit.Rows.Count = 2;
            this.FlxFactorEdit.Rows.DefaultSize = 20;
            this.FlxFactorEdit.Size = new System.Drawing.Size(597, 225);
            this.FlxFactorEdit.StyleInfo = resources.GetString("FlxFactorEdit.StyleInfo");
            this.FlxFactorEdit.TabIndex = 11;
            this.FlxFactorEdit.Tag = "";
            this.FlxFactorEdit.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxFactorEdit_MouseClick_1);
            this.FlxFactorEdit.MouseCaptureChanged += new System.EventHandler(this.FlxFactorEdit_MouseCaptureChanged);
            // 
            // FrmIAssesmentConFactors
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(715, 385);
            this.Controls.Add(this.tabfactor);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmIAssesmentConFactors";
            this.Tag = "Assesment Confidential Factor";
            this.Text = "Assesment Confidential Factor";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmInterviewFactors_FormClosing);
            this.Load += new System.EventHandler(this.FrmInterviewFactors_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmInterviewFactors_KeyPress);
            this.tabfactor.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox4.ResumeLayout(false);
            this.groupBox4.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdCustItemMap)).EndInit();
            this.Edit.ResumeLayout(false);
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxFactorEdit)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabfactor;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button Btnsubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button Btnshowall;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.TextBox Txtentry;
        private System.Windows.Forms.Label label1;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdCustItemMap;
        private System.Windows.Forms.GroupBox groupBox4;
        private System.Windows.Forms.TextBox TxtEntryDt;
        private System.Windows.Forms.TextBox TxtEntryNo;
        public System.Windows.Forms.Label label2;
        public System.Windows.Forms.Label label3;
        private System.Windows.Forms.DateTimePicker Dtp1;
        public System.Windows.Forms.Label lbldate;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxFactorEdit;
    }
}