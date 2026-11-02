namespace SWOT_MFG
{
    partial class FrmToolHistroyCard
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmToolHistroyCard));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.GrdCom = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GrdPOFlx = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.lblHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtToolCode = new System.Windows.Forms.TextBox();
            this.TxtToolName = new System.Windows.Forms.TextBox();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this._btnPrint = new System.Windows.Forms.Button();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label6 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtPartNo = new System.Windows.Forms.TextBox();
            this.TxtPartName = new System.Windows.Forms.TextBox();
            this.TxtQty = new System.Windows.Forms.TextBox();
            this.TxtCustomerPartNo = new System.Windows.Forms.TextBox();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCom)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPOFlx)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.GrdCom);
            this.groupBox1.Controls.Add(this.GrdPOFlx);
            this.groupBox1.Location = new System.Drawing.Point(9, 98);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1038, 408);
            this.groupBox1.TabIndex = 2;
            this.groupBox1.TabStop = false;
            // 
            // GrdCom
            // 
            this.GrdCom.BackColor = System.Drawing.Color.White;
            this.GrdCom.ColumnInfo = resources.GetString("GrdCom.ColumnInfo");
            this.GrdCom.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdCom.ForeColor = System.Drawing.Color.Black;
            this.GrdCom.Location = new System.Drawing.Point(17, 23);
            this.GrdCom.Name = "GrdCom";
            this.GrdCom.Rows.Count = 1;
            this.GrdCom.Rows.DefaultSize = 19;
            this.GrdCom.Size = new System.Drawing.Size(1005, 363);
            this.GrdCom.StyleInfo = resources.GetString("GrdCom.StyleInfo");
            this.GrdCom.TabIndex = 114;
            this.GrdCom.Visible = false;
            // 
            // GrdPOFlx
            // 
            this.GrdPOFlx.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.GrdPOFlx.BackColorFixed = System.Drawing.Color.LightGray;
            this.GrdPOFlx.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdPOFlx.Cols = 11;
            this.GrdPOFlx.ColumnInfo = resources.GetString("GrdPOFlx.ColumnInfo");
            this.GrdPOFlx.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdPOFlx.FixedCols = 0;
            this.GrdPOFlx.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdPOFlx.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdPOFlx.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GrdPOFlx.Location = new System.Drawing.Point(3, 16);
            this.GrdPOFlx.MergeCells = C1.Win.C1FlexGrid.Classic.MergeSettings.flexMergeRestrictRows;
            this.GrdPOFlx.Name = "GrdPOFlx";
            this.GrdPOFlx.NodeClosedPicture = null;
            this.GrdPOFlx.NodeOpenPicture = null;
            this.GrdPOFlx.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdPOFlx.OutlineCol = 0;
            this.GrdPOFlx.Rows = 1;
            this.GrdPOFlx.Size = new System.Drawing.Size(1032, 389);
            this.GrdPOFlx.StyleInfo = resources.GetString("GrdPOFlx.StyleInfo");
            this.GrdPOFlx.TabIndex = 113;
            this.GrdPOFlx.Tree.Column = 0;
            this.GrdPOFlx.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols)
                        | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar)
                        | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdPOFlx.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdPOFlx.Visible = false;
            // 
            // lblHelp
            // 
            this.lblHelp.AutoSize = true;
            this.lblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp.Location = new System.Drawing.Point(437, 11);
            this.lblHelp.Name = "lblHelp";
            this.lblHelp.Size = new System.Drawing.Size(55, 15);
            this.lblHelp.TabIndex = 126;
            this.lblHelp.Text = "Press F1";
            this.lblHelp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(231, 12);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(197, 21);
            this.TxtLocationName.TabIndex = 124;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(133, 12);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(99, 21);
            this.TxtLocationCode.TabIndex = 123;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label4.Location = new System.Drawing.Point(71, 14);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(54, 13);
            this.label4.TabIndex = 122;
            this.label4.Text = "Location :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(58, 45);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(69, 15);
            this.label1.TabIndex = 127;
            this.label1.Text = "Tool Code :";
            // 
            // TxtToolCode
            // 
            this.TxtToolCode.BackColor = System.Drawing.Color.White;
            this.TxtToolCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToolCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToolCode.Location = new System.Drawing.Point(133, 39);
            this.TxtToolCode.Name = "TxtToolCode";
            this.TxtToolCode.ReadOnly = true;
            this.TxtToolCode.Size = new System.Drawing.Size(99, 21);
            this.TxtToolCode.TabIndex = 128;
            this.TxtToolCode.Tag = "S Tool Code";
            this.TxtToolCode.WordWrap = false;
            this.TxtToolCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtToolCode.Enter += new System.EventHandler(this.TxtItemCode_Enter);
            this.TxtToolCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtToolCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            this.TxtToolCode.Leave += new System.EventHandler(this.TxtItemCode_Leave);
            // 
            // TxtToolName
            // 
            this.TxtToolName.BackColor = System.Drawing.Color.White;
            this.TxtToolName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToolName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToolName.Location = new System.Drawing.Point(231, 39);
            this.TxtToolName.Name = "TxtToolName";
            this.TxtToolName.ReadOnly = true;
            this.TxtToolName.Size = new System.Drawing.Size(197, 21);
            this.TxtToolName.TabIndex = 129;
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Location = new System.Drawing.Point(789, 11);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(100, 25);
            this.BtnExcelExport.TabIndex = 133;
            this.BtnExcelExport.Text = "Export to &Excel";
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Location = new System.Drawing.Point(893, 10);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(80, 25);
            this._btnPrint.TabIndex = 132;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(893, 40);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(80, 25);
            this.btnRefresh.TabIndex = 130;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(789, 40);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 25);
            this.BtnProcess.TabIndex = 131;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(497, 13);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(39, 15);
            this.label6.TabIndex = 441;
            this.label6.Text = "Type :";
            this.label6.Visible = false;
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "One Time BreakDown",
            "Break Down"});
            this.CmbType.Location = new System.Drawing.Point(540, 10);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(179, 21);
            this.CmbType.TabIndex = 440;
            this.CmbType.Visible = false;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(437, 41);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(55, 15);
            this.label2.TabIndex = 442;
            this.label2.Text = "Press F1";
            this.label2.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(71, 70);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(54, 15);
            this.label3.TabIndex = 443;
            this.label3.Text = "Part No :";
            // 
            // TxtPartNo
            // 
            this.TxtPartNo.BackColor = System.Drawing.Color.White;
            this.TxtPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartNo.Location = new System.Drawing.Point(134, 64);
            this.TxtPartNo.Name = "TxtPartNo";
            this.TxtPartNo.ReadOnly = true;
            this.TxtPartNo.Size = new System.Drawing.Size(99, 21);
            this.TxtPartNo.TabIndex = 444;
            this.TxtPartNo.Tag = "S Part No";
            this.TxtPartNo.WordWrap = false;
            this.TxtPartNo.DoubleClick += new System.EventHandler(this.TxtPartNo_DoubleClick);
            this.TxtPartNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartNo_KeyDown);
            this.TxtPartNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartNo_KeyPress);
            // 
            // TxtPartName
            // 
            this.TxtPartName.BackColor = System.Drawing.Color.White;
            this.TxtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartName.Location = new System.Drawing.Point(232, 64);
            this.TxtPartName.Name = "TxtPartName";
            this.TxtPartName.ReadOnly = true;
            this.TxtPartName.Size = new System.Drawing.Size(197, 21);
            this.TxtPartName.TabIndex = 445;
            // 
            // TxtQty
            // 
            this.TxtQty.Location = new System.Drawing.Point(578, 64);
            this.TxtQty.Name = "TxtQty";
            this.TxtQty.Size = new System.Drawing.Size(100, 20);
            this.TxtQty.TabIndex = 446;
            this.TxtQty.Visible = false;
            // 
            // TxtCustomerPartNo
            // 
            this.TxtCustomerPartNo.Location = new System.Drawing.Point(578, 41);
            this.TxtCustomerPartNo.Name = "TxtCustomerPartNo";
            this.TxtCustomerPartNo.Size = new System.Drawing.Size(100, 20);
            this.TxtCustomerPartNo.TabIndex = 447;
            this.TxtCustomerPartNo.Visible = false;
            // 
            // FrmToolHistroyCard
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1062, 513);
            this.Controls.Add(this.TxtCustomerPartNo);
            this.Controls.Add(this.TxtQty);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.TxtPartNo);
            this.Controls.Add(this.TxtPartName);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.BtnExcelExport);
            this.Controls.Add(this.CmbType);
            this.Controls.Add(this._btnPrint);
            this.Controls.Add(this.btnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtToolCode);
            this.Controls.Add(this.TxtToolName);
            this.Controls.Add(this.lblHelp);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.groupBox1);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmToolHistroyCard";
            this.Text = "Tool Histroy Card";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMachineHistroyCard_FormClosing);
            this.Load += new System.EventHandler(this.FrmMachineHistroyCard_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmMachineHistroyCard_KeyPress);
            this.groupBox1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdCom)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPOFlx)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdPOFlx;
        private System.Windows.Forms.Label lblHelp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtToolCode;
        private System.Windows.Forms.TextBox TxtToolName;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtPartNo;
        private System.Windows.Forms.TextBox TxtPartName;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdCom;
        private System.Windows.Forms.TextBox TxtQty;
        private System.Windows.Forms.TextBox TxtCustomerPartNo;
    }
}