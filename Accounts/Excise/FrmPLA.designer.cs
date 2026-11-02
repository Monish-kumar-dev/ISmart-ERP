namespace SWOT_MFG
{
    partial class FrmPLA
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPLA));
            this.GrdPla = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.lblLocCode = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblInvNo = new System.Windows.Forms.Label();
            this.TxtInvNo = new System.Windows.Forms.TextBox();
            this.LblHp1 = new System.Windows.Forms.Label();
            this.LblHp2 = new System.Windows.Forms.Label();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.DTP3 = new System.Windows.Forms.DateTimePicker();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPla)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdPla
            // 
            this.GrdPla.AllowEditing = false;
            this.GrdPla.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Columns;
            this.GrdPla.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdPla.ColumnInfo = resources.GetString("GrdPla.ColumnInfo");
            this.GrdPla.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdPla.Location = new System.Drawing.Point(5, 71);
            this.GrdPla.Name = "GrdPla";
            this.GrdPla.Rows.Count = 2;
            this.GrdPla.Rows.DefaultSize = 20;
            this.GrdPla.Rows.Fixed = 2;
            this.GrdPla.Size = new System.Drawing.Size(1324, 478);
            this.GrdPla.StyleInfo = resources.GetString("GrdPla.StyleInfo");
            this.GrdPla.TabIndex = 0;
            // 
            // TxtLocName
            // 
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocName.Location = new System.Drawing.Point(187, 12);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.Size = new System.Drawing.Size(154, 21);
            this.TxtLocName.TabIndex = 449;
            // 
            // lblLocCode
            // 
            this.lblLocCode.AutoSize = true;
            this.lblLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblLocCode.Location = new System.Drawing.Point(-2, 14);
            this.lblLocCode.Name = "lblLocCode";
            this.lblLocCode.Size = new System.Drawing.Size(92, 15);
            this.lblLocCode.TabIndex = 448;
            this.lblLocCode.Text = "Location Code :";
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.Location = new System.Drawing.Point(108, 12);
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.Size = new System.Drawing.Size(79, 21);
            this.TxtLocCode.TabIndex = 447;
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            this.TxtLocCode.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.Location = new System.Drawing.Point(1263, 41);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(66, 24);
            this.button1.TabIndex = 446;
            this.button1.Text = "&Print";
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1263, 8);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(66, 25);
            this.BtnExport.TabIndex = 445;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // CmbPrint
            // 
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(1131, 10);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(126, 23);
            this.CmbPrint.TabIndex = 444;
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(1051, 40);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(74, 24);
            this.btnRefresh.TabIndex = 443;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.SystemColors.ControlText;
            this.BtnProcess.Location = new System.Drawing.Point(1051, 11);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(74, 24);
            this.BtnProcess.TabIndex = 438;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblInvNo
            // 
            this.LblInvNo.AutoSize = true;
            this.LblInvNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInvNo.Location = new System.Drawing.Point(22, 46);
            this.LblInvNo.Name = "LblInvNo";
            this.LblInvNo.Size = new System.Drawing.Size(70, 15);
            this.LblInvNo.TabIndex = 451;
            this.LblInvNo.Text = "Invoice No :";
            // 
            // TxtInvNo
            // 
            this.TxtInvNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInvNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInvNo.Location = new System.Drawing.Point(108, 43);
            this.TxtInvNo.Name = "TxtInvNo";
            this.TxtInvNo.Size = new System.Drawing.Size(233, 21);
            this.TxtInvNo.TabIndex = 450;
            this.TxtInvNo.DoubleClick += new System.EventHandler(this.TxtInvNo_DoubleClick);
            this.TxtInvNo.Enter += new System.EventHandler(this.TxtInvNo_Enter);
            this.TxtInvNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtInvNo_KeyDown);
            this.TxtInvNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtInvNo_KeyPress);
            this.TxtInvNo.Leave += new System.EventHandler(this.TxtInvNo_Leave);
            // 
            // LblHp1
            // 
            this.LblHp1.AutoSize = true;
            this.LblHp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHp1.Location = new System.Drawing.Point(345, 14);
            this.LblHp1.Name = "LblHp1";
            this.LblHp1.Size = new System.Drawing.Size(105, 15);
            this.LblHp1.TabIndex = 452;
            this.LblHp1.Text = "Press F1 For Help";
            this.LblHp1.Visible = false;
            // 
            // LblHp2
            // 
            this.LblHp2.AutoSize = true;
            this.LblHp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp2.ForeColor = System.Drawing.Color.Blue;
            this.LblHp2.Location = new System.Drawing.Point(345, 45);
            this.LblHp2.Name = "LblHp2";
            this.LblHp2.Size = new System.Drawing.Size(105, 15);
            this.LblHp2.TabIndex = 453;
            this.LblHp2.Text = "Press F1 For Help";
            this.LblHp2.Visible = false;
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(939, 13);
            this.TxtAccountYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(100, 21);
            this.TxtAccountYear.TabIndex = 461;
            this.TxtAccountYear.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(853, 15);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(84, 15);
            this.label1.TabIndex = 460;
            this.label1.Text = "Account Year :";
            // 
            // DTP3
            // 
            this.DTP3.Location = new System.Drawing.Point(824, 12);
            this.DTP3.Name = "DTP3";
            this.DTP3.Size = new System.Drawing.Size(21, 21);
            this.DTP3.TabIndex = 459;
            this.DTP3.ValueChanged += new System.EventHandler(this.DTP3_ValueChanged);
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(630, 11);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(21, 21);
            this.DTP2.TabIndex = 458;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(662, 14);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 457;
            this.label2.Text = "To Date :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(453, 13);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(71, 15);
            this.label5.TabIndex = 456;
            this.label5.Text = "From Date :";
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(720, 12);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.ReadOnly = true;
            this.TxtTo.Size = new System.Drawing.Size(126, 21);
            this.TxtTo.TabIndex = 455;
            this.TxtTo.Tag = "S Location";
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(526, 11);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.ReadOnly = true;
            this.TxtFrom.Size = new System.Drawing.Size(126, 21);
            this.TxtFrom.TabIndex = 454;
            this.TxtFrom.Tag = "S Location";
            // 
            // FrmPLA
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1333, 549);
            this.Controls.Add(this.TxtAccountYear);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.DTP3);
            this.Controls.Add(this.DTP2);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.LblHp2);
            this.Controls.Add(this.LblHp1);
            this.Controls.Add(this.LblInvNo);
            this.Controls.Add(this.TxtInvNo);
            this.Controls.Add(this.TxtLocName);
            this.Controls.Add(this.lblLocCode);
            this.Controls.Add(this.TxtLocCode);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.btnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.GrdPla);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmPLA";
            this.Text = "PERSONAL LEDGER ACCOUNT FOR THE MONTH (PLA)";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmPLA_FormClosing);
            this.Load += new System.EventHandler(this.FrmPLA_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdPla)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GrdPla;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.Label lblLocCode;
        private System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblInvNo;
        private System.Windows.Forms.TextBox TxtInvNo;
        private System.Windows.Forms.Label LblHp1;
        private System.Windows.Forms.Label LblHp2;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker DTP3;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
    }
}