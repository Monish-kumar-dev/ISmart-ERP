namespace SWOT_MFG
{
    partial class FrmDebitNotePend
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmDebitNotePend));
            this.TxtPndPartyCode = new System.Windows.Forms.TextBox();
            this.TxtPndPartyName = new System.Windows.Forms.TextBox();
            this.BtnPndRefresh = new System.Windows.Forms.Button();
            this.BtnPndProcess = new System.Windows.Forms.Button();
            this.BtnPndShowAll = new System.Windows.Forms.Button();
            this.label37 = new System.Windows.Forms.Label();
            this.TxtPndGRNNo = new System.Windows.Forms.TextBox();
            this.label27 = new System.Windows.Forms.Label();
            this.TxtPndBillNo = new System.Windows.Forms.TextBox();
            this.LblSVocherNo = new System.Windows.Forms.Label();
            this.TxtSLocationCode = new System.Windows.Forms.TextBox();
            this.TxtSLocationName = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.CmbDebitNote = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.GrdDebit = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            ((System.ComponentModel.ISupportInitialize)(this.GrdDebit)).BeginInit();
            this.SuspendLayout();
            // 
            // TxtPndPartyCode
            // 
            this.TxtPndPartyCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPndPartyCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPndPartyCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPndPartyCode.Location = new System.Drawing.Point(137, 45);
            this.TxtPndPartyCode.MaxLength = 50;
            this.TxtPndPartyCode.Name = "TxtPndPartyCode";
            this.TxtPndPartyCode.Size = new System.Drawing.Size(83, 21);
            this.TxtPndPartyCode.TabIndex = 6672;
            this.TxtPndPartyCode.TabStop = false;
            this.TxtPndPartyCode.Tag = "";
            this.TxtPndPartyCode.DoubleClick += new System.EventHandler(this.TxtPndPartyCode_DoubleClick);
            this.TxtPndPartyCode.Enter += new System.EventHandler(this.TxtPndPartyCode_Enter);
            this.TxtPndPartyCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPndPartyCode_KeyDown);
            this.TxtPndPartyCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPndPartyCode_KeyPress);
            this.TxtPndPartyCode.Leave += new System.EventHandler(this.TxtPndPartyCode_Leave);
            // 
            // TxtPndPartyName
            // 
            this.TxtPndPartyName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPndPartyName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPndPartyName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPndPartyName.Location = new System.Drawing.Point(217, 45);
            this.TxtPndPartyName.MaxLength = 50;
            this.TxtPndPartyName.Name = "TxtPndPartyName";
            this.TxtPndPartyName.Size = new System.Drawing.Size(203, 21);
            this.TxtPndPartyName.TabIndex = 6676;
            this.TxtPndPartyName.TabStop = false;
            this.TxtPndPartyName.Tag = "";
            // 
            // BtnPndRefresh
            // 
            this.BtnPndRefresh.BackColor = System.Drawing.Color.White;
            this.BtnPndRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPndRefresh.BackgroundImage")));
            this.BtnPndRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPndRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPndRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnPndRefresh.Location = new System.Drawing.Point(1064, 21);
            this.BtnPndRefresh.Name = "BtnPndRefresh";
            this.BtnPndRefresh.Size = new System.Drawing.Size(100, 34);
            this.BtnPndRefresh.TabIndex = 6681;
            this.BtnPndRefresh.TabStop = false;
            this.BtnPndRefresh.Text = "&Refresh";
            this.BtnPndRefresh.UseVisualStyleBackColor = false;
            this.BtnPndRefresh.Click += new System.EventHandler(this.BtnPndRefresh_Click);
            // 
            // BtnPndProcess
            // 
            this.BtnPndProcess.BackColor = System.Drawing.Color.White;
            this.BtnPndProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPndProcess.BackgroundImage")));
            this.BtnPndProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPndProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPndProcess.ForeColor = System.Drawing.Color.White;
            this.BtnPndProcess.Location = new System.Drawing.Point(960, 21);
            this.BtnPndProcess.Name = "BtnPndProcess";
            this.BtnPndProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnPndProcess.TabIndex = 6679;
            this.BtnPndProcess.TabStop = false;
            this.BtnPndProcess.Text = "Pr&ocess";
            this.BtnPndProcess.UseVisualStyleBackColor = false;
            this.BtnPndProcess.Click += new System.EventHandler(this.BtnPndProcess_Click);
            // 
            // BtnPndShowAll
            // 
            this.BtnPndShowAll.BackColor = System.Drawing.Color.White;
            this.BtnPndShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPndShowAll.BackgroundImage")));
            this.BtnPndShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPndShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPndShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnPndShowAll.Location = new System.Drawing.Point(1166, 21);
            this.BtnPndShowAll.Name = "BtnPndShowAll";
            this.BtnPndShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnPndShowAll.TabIndex = 6680;
            this.BtnPndShowAll.TabStop = false;
            this.BtnPndShowAll.Text = "Sho&w All";
            this.BtnPndShowAll.UseVisualStyleBackColor = false;
            this.BtnPndShowAll.Click += new System.EventHandler(this.BtnPndShowAll_Click);
            // 
            // label37
            // 
            this.label37.AutoSize = true;
            this.label37.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label37.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label37.Location = new System.Drawing.Point(463, 21);
            this.label37.Name = "label37";
            this.label37.Size = new System.Drawing.Size(59, 15);
            this.label37.TabIndex = 6675;
            this.label37.Text = "GRN No :";
            // 
            // TxtPndGRNNo
            // 
            this.TxtPndGRNNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPndGRNNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPndGRNNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPndGRNNo.Location = new System.Drawing.Point(527, 18);
            this.TxtPndGRNNo.MaxLength = 50;
            this.TxtPndGRNNo.Name = "TxtPndGRNNo";
            this.TxtPndGRNNo.Size = new System.Drawing.Size(146, 21);
            this.TxtPndGRNNo.TabIndex = 6677;
            this.TxtPndGRNNo.TabStop = false;
            this.TxtPndGRNNo.Tag = "";
            this.TxtPndGRNNo.DoubleClick += new System.EventHandler(this.TxtPndGRNNo_DoubleClick);
            this.TxtPndGRNNo.Enter += new System.EventHandler(this.TxtPndGRNNo_Enter);
            this.TxtPndGRNNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPndGRNNo_KeyDown);
            this.TxtPndGRNNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPndGRNNo_KeyPress);
            this.TxtPndGRNNo.Leave += new System.EventHandler(this.TxtPndGRNNo_Leave);
            // 
            // label27
            // 
            this.label27.AutoSize = true;
            this.label27.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label27.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label27.Location = new System.Drawing.Point(473, 48);
            this.label27.Name = "label27";
            this.label27.Size = new System.Drawing.Size(49, 15);
            this.label27.TabIndex = 6674;
            this.label27.Text = "Bill No :";
            // 
            // TxtPndBillNo
            // 
            this.TxtPndBillNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPndBillNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPndBillNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPndBillNo.Location = new System.Drawing.Point(527, 45);
            this.TxtPndBillNo.MaxLength = 50;
            this.TxtPndBillNo.Name = "TxtPndBillNo";
            this.TxtPndBillNo.Size = new System.Drawing.Size(146, 21);
            this.TxtPndBillNo.TabIndex = 6678;
            this.TxtPndBillNo.TabStop = false;
            this.TxtPndBillNo.Tag = "";
            this.TxtPndBillNo.DoubleClick += new System.EventHandler(this.TxtPndBillNo_DoubleClick);
            this.TxtPndBillNo.Enter += new System.EventHandler(this.TxtPndBillNo_Enter);
            this.TxtPndBillNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPndBillNo_KeyDown);
            this.TxtPndBillNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPndBillNo_KeyPress);
            this.TxtPndBillNo.Leave += new System.EventHandler(this.TxtPndBillNo_Leave);
            // 
            // LblSVocherNo
            // 
            this.LblSVocherNo.AutoSize = true;
            this.LblSVocherNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSVocherNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSVocherNo.Location = new System.Drawing.Point(61, 48);
            this.LblSVocherNo.Name = "LblSVocherNo";
            this.LblSVocherNo.Size = new System.Drawing.Size(72, 15);
            this.LblSVocherNo.TabIndex = 6673;
            this.LblSVocherNo.Text = "Party Code :";
            // 
            // TxtSLocationCode
            // 
            this.TxtSLocationCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLocationCode.Location = new System.Drawing.Point(137, 18);
            this.TxtSLocationCode.MaxLength = 50;
            this.TxtSLocationCode.Name = "TxtSLocationCode";
            this.TxtSLocationCode.Size = new System.Drawing.Size(94, 21);
            this.TxtSLocationCode.TabIndex = 6683;
            this.TxtSLocationCode.TabStop = false;
            this.TxtSLocationCode.Tag = "";
            this.TxtSLocationCode.DoubleClick += new System.EventHandler(this.TxtSLocationCode_DoubleClick);
            this.TxtSLocationCode.Enter += new System.EventHandler(this.TxtSLocationCode_Enter);
            this.TxtSLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSLocationCode_KeyDown);
            this.TxtSLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSLocationCode_KeyPress);
            this.TxtSLocationCode.Leave += new System.EventHandler(this.TxtSLocationCode_Leave);
            // 
            // TxtSLocationName
            // 
            this.TxtSLocationName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLocationName.Location = new System.Drawing.Point(229, 18);
            this.TxtSLocationName.MaxLength = 50;
            this.TxtSLocationName.Name = "TxtSLocationName";
            this.TxtSLocationName.Size = new System.Drawing.Size(191, 21);
            this.TxtSLocationName.TabIndex = 6685;
            this.TxtSLocationName.TabStop = false;
            this.TxtSLocationName.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(73, 21);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(60, 15);
            this.label1.TabIndex = 6684;
            this.label1.Text = "Location :";
            // 
            // CmbDebitNote
            // 
            this.CmbDebitNote.FormattingEnabled = true;
            this.CmbDebitNote.Items.AddRange(new object[] {
            "Select",
            "Quantity differences",
            "Rate differences"});
            this.CmbDebitNote.Location = new System.Drawing.Point(801, 27);
            this.CmbDebitNote.Name = "CmbDebitNote";
            this.CmbDebitNote.Size = new System.Drawing.Size(121, 23);
            this.CmbDebitNote.TabIndex = 6686;
            this.CmbDebitNote.SelectedIndexChanged += new System.EventHandler(this.CmbDebitNote_SelectedIndexChanged);
            this.CmbDebitNote.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbDebitNote_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(699, 30);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(100, 15);
            this.label2.TabIndex = 6687;
            this.label2.Text = "Debit Note Type :";
            // 
            // GrdDebit
            // 
            this.GrdDebit.Cols = 17;
            this.GrdDebit.ColumnInfo = resources.GetString("GrdDebit.ColumnInfo");
            this.GrdDebit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdDebit.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GrdDebit.Location = new System.Drawing.Point(12, 78);
            this.GrdDebit.Name = "GrdDebit";
            this.GrdDebit.NodeClosedPicture = null;
            this.GrdDebit.NodeOpenPicture = null;
            this.GrdDebit.OutlineCol = -1;
            this.GrdDebit.Rows = 2;
            this.GrdDebit.Size = new System.Drawing.Size(1281, 429);
            this.GrdDebit.StyleInfo = resources.GetString("GrdDebit.StyleInfo");
            this.GrdDebit.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdDebit.TabIndex = 6688;
            this.GrdDebit.TabStop = false;
            this.GrdDebit.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmDebitNotePend
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1305, 519);
            this.Controls.Add(this.GrdDebit);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.CmbDebitNote);
            this.Controls.Add(this.TxtSLocationCode);
            this.Controls.Add(this.TxtSLocationName);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtPndPartyCode);
            this.Controls.Add(this.TxtPndPartyName);
            this.Controls.Add(this.BtnPndRefresh);
            this.Controls.Add(this.BtnPndProcess);
            this.Controls.Add(this.BtnPndShowAll);
            this.Controls.Add(this.label37);
            this.Controls.Add(this.TxtPndGRNNo);
            this.Controls.Add(this.label27);
            this.Controls.Add(this.TxtPndBillNo);
            this.Controls.Add(this.LblSVocherNo);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmDebitNotePend";
            this.Text = "Debit Note Pending";
            this.Activated += new System.EventHandler(this.FrmDebitNotePend_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmDebitNotePend_FormClosing);
            this.Load += new System.EventHandler(this.FrmDebitNotePend_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmDebitNotePend_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdDebit)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.TextBox TxtPndPartyCode;
        private System.Windows.Forms.TextBox TxtPndPartyName;
        private System.Windows.Forms.Button BtnPndRefresh;
        private System.Windows.Forms.Button BtnPndProcess;
        private System.Windows.Forms.Button BtnPndShowAll;
        private System.Windows.Forms.Label label37;
        private System.Windows.Forms.TextBox TxtPndGRNNo;
        private System.Windows.Forms.Label label27;
        private System.Windows.Forms.TextBox TxtPndBillNo;
        private System.Windows.Forms.Label LblSVocherNo;
        private System.Windows.Forms.TextBox TxtSLocationCode;
        private System.Windows.Forms.TextBox TxtSLocationName;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbDebitNote;
        private System.Windows.Forms.Label label2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdDebit;

    }
}