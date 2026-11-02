namespace SWOT_MFG
{
    partial class FrmMaterialStatusReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMaterialStatusReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.TxtScopes = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            this.lblHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.LblLoc = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.tXTNAME = new System.Windows.Forms.TextBox();
            this.CmpStatus = new System.Windows.Forms.ComboBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtPriority = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.LblCustCode = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlexProcess = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtScope = new System.Windows.Forms.TextBox();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexProcess)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this.TxtScopes);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.lblHelp);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.LblLoc);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Location = new System.Drawing.Point(0, 5);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1010, 76);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(917, 18);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 489;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // TxtScopes
            // 
            this.TxtScopes.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.TxtScopes.Image = ((System.Drawing.Image)(resources.GetObject("TxtScopes.Image")));
            this.TxtScopes.Location = new System.Drawing.Point(955, 18);
            this.TxtScopes.Name = "TxtScopes";
            this.TxtScopes.Size = new System.Drawing.Size(33, 28);
            this.TxtScopes.TabIndex = 488;
            this.TxtScopes.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(874, 18);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(38, 28);
            this.BtnRefresh.TabIndex = 487;
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(59, 45);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(51, 15);
            this.label2.TabIndex = 491;
            this.label2.Text = "Scope  :";
            // 
            // lblHelp
            // 
            this.lblHelp.AutoSize = true;
            this.lblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp.Location = new System.Drawing.Point(401, 20);
            this.lblHelp.Name = "lblHelp";
            this.lblHelp.Size = new System.Drawing.Size(58, 15);
            this.lblHelp.TabIndex = 473;
            this.lblHelp.Text = "Press F1 ";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(113, 16);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(284, 21);
            this.TxtLocationName.TabIndex = 471;
            this.TxtLocationName.DoubleClick += new System.EventHandler(this.TxtLocationName_DoubleClick);
            this.TxtLocationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationName_KeyDown);
            this.TxtLocationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationName_KeyPress);
            // 
            // LblLoc
            // 
            this.LblLoc.AutoSize = true;
            this.LblLoc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoc.Location = new System.Drawing.Point(18, 19);
            this.LblLoc.Name = "LblLoc";
            this.LblLoc.Size = new System.Drawing.Size(92, 15);
            this.LblLoc.TabIndex = 472;
            this.LblLoc.Text = "Work order No :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(778, 17);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(90, 29);
            this.BtnProcess.TabIndex = 469;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // tXTNAME
            // 
            this.tXTNAME.BackColor = System.Drawing.Color.White;
            this.tXTNAME.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.tXTNAME.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tXTNAME.Location = new System.Drawing.Point(255, 134);
            this.tXTNAME.Name = "tXTNAME";
            this.tXTNAME.ReadOnly = true;
            this.tXTNAME.Size = new System.Drawing.Size(223, 21);
            this.tXTNAME.TabIndex = 491;
            this.tXTNAME.Tag = "";
            // 
            // CmpStatus
            // 
            this.CmpStatus.FormattingEnabled = true;
            this.CmpStatus.Items.AddRange(new object[] {
            "Completed",
            "Pending"});
            this.CmpStatus.Location = new System.Drawing.Point(478, 133);
            this.CmpStatus.Name = "CmpStatus";
            this.CmpStatus.Size = new System.Drawing.Size(184, 21);
            this.CmpStatus.TabIndex = 490;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(718, 115);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(58, 15);
            this.label6.TabIndex = 486;
            this.label6.Text = "Press F1 ";
            // 
            // TxtPriority
            // 
            this.TxtPriority.BackColor = System.Drawing.Color.White;
            this.TxtPriority.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPriority.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPriority.Location = new System.Drawing.Point(567, 112);
            this.TxtPriority.Name = "TxtPriority";
            this.TxtPriority.ReadOnly = true;
            this.TxtPriority.Size = new System.Drawing.Size(147, 21);
            this.TxtPriority.TabIndex = 481;
            this.TxtPriority.Tag = "";
            this.TxtPriority.DoubleClick += new System.EventHandler(this.TxtPriority_DoubleClick);
            this.TxtPriority.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPriority_KeyDown);
            this.TxtPriority.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPriority_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(510, 115);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(50, 15);
            this.label3.TabIndex = 482;
            this.label3.Text = "Priority :";
            // 
            // LblCustCode
            // 
            this.LblCustCode.AutoSize = true;
            this.LblCustCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblCustCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCustCode.Location = new System.Drawing.Point(424, 134);
            this.LblCustCode.Name = "LblCustCode";
            this.LblCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCustCode.Size = new System.Drawing.Size(47, 15);
            this.LblCustCode.TabIndex = 476;
            this.LblCustCode.Text = "Status :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FlexProcess);
            this.groupBox2.Controls.Add(this.CmpStatus);
            this.groupBox2.Controls.Add(this.LblCustCode);
            this.groupBox2.Controls.Add(this.label3);
            this.groupBox2.Controls.Add(this.label6);
            this.groupBox2.Controls.Add(this.TxtPriority);
            this.groupBox2.Controls.Add(this.tXTNAME);
            this.groupBox2.Location = new System.Drawing.Point(4, 87);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1009, 549);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FlexProcess
            // 
            this.FlexProcess.ColumnInfo = "10,1,0,0,0,95,Columns:";
            this.FlexProcess.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlexProcess.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlexProcess.Location = new System.Drawing.Point(3, 16);
            this.FlexProcess.Name = "FlexProcess";
            this.FlexProcess.NodeClosedPicture = null;
            this.FlexProcess.NodeOpenPicture = null;
            this.FlexProcess.OutlineCol = -1;
            this.FlexProcess.Rows = 1;
            this.FlexProcess.Size = new System.Drawing.Size(1003, 530);
            this.FlexProcess.TabIndex = 0;
            this.FlexProcess.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(401, 52);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(58, 15);
            this.label1.TabIndex = 492;
            this.label1.Text = "Press F1 ";
            // 
            // TxtScope
            // 
            this.TxtScope.BackColor = System.Drawing.Color.White;
            this.TxtScope.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtScope.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtScope.Location = new System.Drawing.Point(113, 48);
            this.TxtScope.Name = "TxtScope";
            this.TxtScope.ReadOnly = true;
            this.TxtScope.Size = new System.Drawing.Size(284, 21);
            this.TxtScope.TabIndex = 490;
            this.TxtScope.DoubleClick += new System.EventHandler(this.TxtScope_DoubleClick);
            this.TxtScope.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtScope_KeyDown);
            this.TxtScope.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtScope_KeyPress);
            // 
            // FrmMaterialStatusReport
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1016, 634);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.TxtScope);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMaterialStatusReport";
            this.Text = "Manfacturing Process ";
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexProcess)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button TxtScopes;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtPriority;
        private System.Windows.Forms.Label label3;
        public System.Windows.Forms.Label LblCustCode;
        private System.Windows.Forms.Label lblHelp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label LblLoc;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlexProcess;
        private System.Windows.Forms.ComboBox CmpStatus;
        private System.Windows.Forms.TextBox tXTNAME;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtScope;
    }
}