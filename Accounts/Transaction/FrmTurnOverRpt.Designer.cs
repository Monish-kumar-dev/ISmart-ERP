namespace SWOT_MFG
{
    partial class FrmTurnOverRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTurnOverRpt));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.radbtnJC = new System.Windows.Forms.RadioButton();
            this.radbtnNormal = new System.Windows.Forms.RadioButton();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.DTPState2 = new System.Windows.Forms.DateTimePicker();
            this.DTPState1 = new System.Windows.Forms.DateTimePicker();
            this.label13 = new System.Windows.Forms.Label();
            this.label14 = new System.Windows.Forms.Label();
            this.TxtStateToDt = new System.Windows.Forms.TextBox();
            this.TxtStateFromDt = new System.Windows.Forms.TextBox();
            this.label12 = new System.Windows.Forms.Label();
            this.CmbJCState = new System.Windows.Forms.ComboBox();
            this.label11 = new System.Windows.Forms.Label();
            this.CmbState = new System.Windows.Forms.ComboBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxGrdTurnOver = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdTurnOver)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.DTPState2);
            this.groupBox1.Controls.Add(this.DTPState1);
            this.groupBox1.Controls.Add(this.label13);
            this.groupBox1.Controls.Add(this.label14);
            this.groupBox1.Controls.Add(this.TxtStateToDt);
            this.groupBox1.Controls.Add(this.TxtStateFromDt);
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.CmbJCState);
            this.groupBox1.Controls.Add(this.radbtnJC);
            this.groupBox1.Controls.Add(this.radbtnNormal);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.label11);
            this.groupBox1.Controls.Add(this.CmbState);
            this.groupBox1.Location = new System.Drawing.Point(5, -1);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1311, 57);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // radbtnJC
            // 
            this.radbtnJC.AutoSize = true;
            this.radbtnJC.Location = new System.Drawing.Point(329, 20);
            this.radbtnJC.Name = "radbtnJC";
            this.radbtnJC.Size = new System.Drawing.Size(39, 19);
            this.radbtnJC.TabIndex = 476;
            this.radbtnJC.TabStop = true;
            this.radbtnJC.Text = "JC";
            this.radbtnJC.UseVisualStyleBackColor = true;
            this.radbtnJC.Visible = false;
            this.radbtnJC.CheckedChanged += new System.EventHandler(this.radbtnJC_CheckedChanged);
            // 
            // radbtnNormal
            // 
            this.radbtnNormal.AutoSize = true;
            this.radbtnNormal.Location = new System.Drawing.Point(384, 20);
            this.radbtnNormal.Name = "radbtnNormal";
            this.radbtnNormal.Size = new System.Drawing.Size(66, 19);
            this.radbtnNormal.TabIndex = 477;
            this.radbtnNormal.TabStop = true;
            this.radbtnNormal.Text = "Normal";
            this.radbtnNormal.UseVisualStyleBackColor = true;
            this.radbtnNormal.Visible = false;
            this.radbtnNormal.CheckedChanged += new System.EventHandler(this.radbtnNormal_CheckedChanged);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1155, 18);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(88, 28);
            this.BtnExport.TabIndex = 475;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(1062, 18);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(88, 28);
            this.BtnRefresh.TabIndex = 474;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(969, 18);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(88, 28);
            this.BtnProcess.TabIndex = 473;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // DTPState2
            // 
            this.DTPState2.Location = new System.Drawing.Point(772, 21);
            this.DTPState2.Name = "DTPState2";
            this.DTPState2.Size = new System.Drawing.Size(19, 21);
            this.DTPState2.TabIndex = 472;
            this.DTPState2.ValueChanged += new System.EventHandler(this.DTPState2_ValueChanged);
            this.DTPState2.Validated += new System.EventHandler(this.DTPState2_Validated);
            // 
            // DTPState1
            // 
            this.DTPState1.Location = new System.Drawing.Point(596, 21);
            this.DTPState1.Name = "DTPState1";
            this.DTPState1.Size = new System.Drawing.Size(19, 21);
            this.DTPState1.TabIndex = 471;
            this.DTPState1.ValueChanged += new System.EventHandler(this.DTPState1_ValueChanged);
            this.DTPState1.Validated += new System.EventHandler(this.DTPState1_Validated);
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.Location = new System.Drawing.Point(624, 23);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(56, 15);
            this.label13.TabIndex = 470;
            this.label13.Text = "To Date :";
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.Location = new System.Drawing.Point(433, 24);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(71, 15);
            this.label14.TabIndex = 469;
            this.label14.Text = "From Date :";
            // 
            // TxtStateToDt
            // 
            this.TxtStateToDt.BackColor = System.Drawing.Color.White;
            this.TxtStateToDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtStateToDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtStateToDt.Location = new System.Drawing.Point(683, 21);
            this.TxtStateToDt.Name = "TxtStateToDt";
            this.TxtStateToDt.ReadOnly = true;
            this.TxtStateToDt.Size = new System.Drawing.Size(108, 21);
            this.TxtStateToDt.TabIndex = 468;
            this.TxtStateToDt.Tag = "S Location";
            this.TxtStateToDt.Validated += new System.EventHandler(this.TxtStateToDt_Validated);
            // 
            // TxtStateFromDt
            // 
            this.TxtStateFromDt.BackColor = System.Drawing.Color.White;
            this.TxtStateFromDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtStateFromDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtStateFromDt.Location = new System.Drawing.Point(507, 21);
            this.TxtStateFromDt.Name = "TxtStateFromDt";
            this.TxtStateFromDt.ReadOnly = true;
            this.TxtStateFromDt.Size = new System.Drawing.Size(108, 21);
            this.TxtStateFromDt.TabIndex = 467;
            this.TxtStateFromDt.Tag = "S Location";
            this.TxtStateFromDt.Validated += new System.EventHandler(this.TxtStateFromDt_Validated);
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.ForeColor = System.Drawing.Color.Black;
            this.label12.Location = new System.Drawing.Point(347, 22);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(27, 15);
            this.label12.TabIndex = 465;
            this.label12.Text = "JC :";
            // 
            // CmbJCState
            // 
            this.CmbJCState.BackColor = System.Drawing.SystemColors.Window;
            this.CmbJCState.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbJCState.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbJCState.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbJCState.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbJCState.Items.AddRange(new object[] {
            "1",
            "2",
            "3",
            "4",
            "5",
            "6",
            "7",
            "8",
            "9",
            "10",
            "11",
            "12",
            "13"});
            this.CmbJCState.Location = new System.Drawing.Point(380, 19);
            this.CmbJCState.Name = "CmbJCState";
            this.CmbJCState.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbJCState.Size = new System.Drawing.Size(47, 23);
            this.CmbJCState.TabIndex = 466;
            this.CmbJCState.Tag = "";
            this.CmbJCState.SelectedIndexChanged += new System.EventHandler(this.CmbJCState_SelectedIndexChanged);
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.ForeColor = System.Drawing.Color.Black;
            this.label11.Location = new System.Drawing.Point(9, 23);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(41, 15);
            this.label11.TabIndex = 457;
            this.label11.Text = "State :";
            // 
            // CmbState
            // 
            this.CmbState.BackColor = System.Drawing.SystemColors.Window;
            this.CmbState.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbState.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbState.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbState.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbState.Location = new System.Drawing.Point(53, 20);
            this.CmbState.Name = "CmbState";
            this.CmbState.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbState.Size = new System.Drawing.Size(227, 23);
            this.CmbState.TabIndex = 458;
            this.CmbState.Tag = "";
            this.CmbState.SelectedIndexChanged += new System.EventHandler(this.CmbState_SelectedIndexChanged);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FlxGrdTurnOver);
            this.groupBox2.Location = new System.Drawing.Point(5, 58);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1311, 456);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FlxGrdTurnOver
            // 
            this.FlxGrdTurnOver.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.FlxGrdTurnOver.ColumnInfo = "10,0,0,0,0,100,Columns:0{AllowMerging:True;AllowEditing:False;}\t1{AllowMerging:Tr" +
                "ue;AllowEditing:False;}\t";
            this.FlxGrdTurnOver.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxGrdTurnOver.FixedCols = 0;
            this.FlxGrdTurnOver.FixedRows = 3;
            this.FlxGrdTurnOver.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdTurnOver.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlxGrdTurnOver.Location = new System.Drawing.Point(3, 17);
            this.FlxGrdTurnOver.Name = "FlxGrdTurnOver";
            this.FlxGrdTurnOver.NodeClosedPicture = null;
            this.FlxGrdTurnOver.NodeOpenPicture = null;
            this.FlxGrdTurnOver.OutlineCol = -1;
            this.FlxGrdTurnOver.Size = new System.Drawing.Size(1305, 436);
            this.FlxGrdTurnOver.StyleInfo = resources.GetString("FlxGrdTurnOver.StyleInfo");
            this.FlxGrdTurnOver.TabIndex = 0;
            this.FlxGrdTurnOver.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmTurnOverRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1319, 519);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTurnOverRpt";
            this.Text = "Turn Over";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmTurnOverRpt_FormClosing);
            this.Load += new System.EventHandler(this.FrmTurnOverRpt_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmTurnOverRpt_KeyPress);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdTurnOver)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.DateTimePicker DTPState2;
        private System.Windows.Forms.DateTimePicker DTPState1;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.TextBox TxtStateToDt;
        private System.Windows.Forms.TextBox TxtStateFromDt;
        private System.Windows.Forms.Label label12;
        public System.Windows.Forms.ComboBox CmbJCState;
        private System.Windows.Forms.Label label11;
        public System.Windows.Forms.ComboBox CmbState;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnExport;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxGrdTurnOver;
        private System.Windows.Forms.RadioButton radbtnJC;
        private System.Windows.Forms.RadioButton radbtnNormal;
    }
}