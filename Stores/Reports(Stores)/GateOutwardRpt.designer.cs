namespace  SWOT_MFG

{
    partial class GateOutwardRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(GateOutwardRpt));
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.lblHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLoc = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.GrdCustVsMon = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.lblhelp1 = new System.Windows.Forms.Label();
            this.TxtvendorName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.TxtOutwardNo = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtVendorCode = new System.Windows.Forms.TextBox();
            this._flex = new SWOT_MFG.C1FlexDataTree();
            this.TxtTransNo = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCustVsMon)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this._flex)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(1083, 37);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(80, 25);
            this.BtnProcess.TabIndex = 7;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.SystemColors.Control;
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.Black;
            this.BtnCancel.Location = new System.Drawing.Point(1083, 9);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(80, 25);
            this.BtnCancel.TabIndex = 8;
            this.BtnCancel.Text = "&Refresh";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // lblHelp
            // 
            this.lblHelp.AutoSize = true;
            this.lblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp.Location = new System.Drawing.Point(386, 8);
            this.lblHelp.Name = "lblHelp";
            this.lblHelp.Size = new System.Drawing.Size(58, 15);
            this.lblHelp.TabIndex = 375;
            this.lblHelp.Text = "Press F1 ";
            this.lblHelp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(183, 6);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(187, 21);
            this.TxtLocationName.TabIndex = 372;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(101, 6);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(83, 21);
            this.TxtLocationCode.TabIndex = 371;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter_1);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave_1);
            // 
            // LblLoc
            // 
            this.LblLoc.AutoSize = true;
            this.LblLoc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoc.Location = new System.Drawing.Point(6, 8);
            this.LblLoc.Name = "LblLoc";
            this.LblLoc.Size = new System.Drawing.Size(92, 15);
            this.LblLoc.TabIndex = 373;
            this.LblLoc.Text = "Location Code :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(373, 8);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 374;
            this.label4.Text = "*";
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(1169, 37);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(80, 25);
            this.BtnPrint.TabIndex = 392;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1169, 10);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(80, 25);
            this.BtnExport.TabIndex = 426;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // GrdCustVsMon
            // 
            this.GrdCustVsMon.BackColor = System.Drawing.Color.GhostWhite;
            this.GrdCustVsMon.BackColorAlternate = System.Drawing.Color.GhostWhite;
            this.GrdCustVsMon.BackColorBkg = System.Drawing.Color.Lavender;
            this.GrdCustVsMon.BackColorFixed = System.Drawing.Color.Purple;
            this.GrdCustVsMon.BackColorSel = System.Drawing.Color.Teal;
            this.GrdCustVsMon.Cols = 13;
            this.GrdCustVsMon.ColumnInfo = "13,1,0,0,0,100,Columns:1{AllowDragging:False;}\t";
            this.GrdCustVsMon.ExplorerBar = C1.Win.C1FlexGrid.Classic.ExplorerBarSettings.flexExSortShow;
            this.GrdCustVsMon.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdCustVsMon.ForeColor = System.Drawing.Color.MidnightBlue;
            this.GrdCustVsMon.ForeColorFixed = System.Drawing.Color.White;
            this.GrdCustVsMon.ForeColorSel = System.Drawing.Color.PaleGreen;
            this.GrdCustVsMon.GridColor = System.Drawing.Color.RoyalBlue;
            this.GrdCustVsMon.GridColorFixed = System.Drawing.Color.Black;
            this.GrdCustVsMon.Location = new System.Drawing.Point(26, 70);
            this.GrdCustVsMon.Name = "GrdCustVsMon";
            this.GrdCustVsMon.NodeClosedPicture = null;
            this.GrdCustVsMon.NodeOpenPicture = null;
            this.GrdCustVsMon.OutlineCol = -1;
            this.GrdCustVsMon.Size = new System.Drawing.Size(1256, 478);
            this.GrdCustVsMon.StyleInfo = resources.GetString("GrdCustVsMon.StyleInfo");
            this.GrdCustVsMon.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdCustVsMon.TabIndex = 428;
            this.GrdCustVsMon.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Location = new System.Drawing.Point(101, 34);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(170, 23);
            this.CmbType.TabIndex = 429;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            this.CmbType.Enter += new System.EventHandler(this.CmbType_Enter);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(59, 38);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(39, 15);
            this.label1.TabIndex = 430;
            this.label1.Text = "Type :";
            // 
            // lblhelp1
            // 
            this.lblhelp1.AutoSize = true;
            this.lblhelp1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lblhelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp1.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp1.Location = new System.Drawing.Point(762, 10);
            this.lblhelp1.Name = "lblhelp1";
            this.lblhelp1.Size = new System.Drawing.Size(58, 15);
            this.lblhelp1.TabIndex = 433;
            this.lblhelp1.Text = "Press F1 ";
            this.lblhelp1.Visible = false;
            // 
            // TxtvendorName
            // 
            this.TxtvendorName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtvendorName.Location = new System.Drawing.Point(547, 6);
            this.TxtvendorName.Name = "TxtvendorName";
            this.TxtvendorName.Size = new System.Drawing.Size(207, 21);
            this.TxtvendorName.TabIndex = 432;
            this.TxtvendorName.DoubleClick += new System.EventHandler(this.TxtvendorName_DoubleClick);
            this.TxtvendorName.Enter += new System.EventHandler(this.TxtvendorName_Enter);
            this.TxtvendorName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtvendorName_KeyDown);
            this.TxtvendorName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtvendorName_KeyPress);
            this.TxtvendorName.Leave += new System.EventHandler(this.TxtvendorName_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(452, 7);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(92, 15);
            this.label3.TabIndex = 431;
            this.label3.Text = "Vendor  Name :";
            // 
            // DTP6
            // 
            this.DTP6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP6.Location = new System.Drawing.Point(1011, 36);
            this.DTP6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(19, 21);
            this.DTP6.TabIndex = 439;
            this.DTP6.ValueChanged += new System.EventHandler(this.DTP6_ValueChanged);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(940, 36);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(90, 21);
            this.TxtTo.TabIndex = 438;
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(909, 38);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 437;
            this.LblTo.Text = "To :";
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(1011, 9);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.MinimumSize = new System.Drawing.Size(4, 21);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 436;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(940, 9);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(85, 21);
            this.TxtFrom.TabIndex = 435;
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(894, 11);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 434;
            this.LblFrom.Text = "From :";
            // 
            // TxtOutwardNo
            // 
            this.TxtOutwardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOutwardNo.Location = new System.Drawing.Point(366, 35);
            this.TxtOutwardNo.Name = "TxtOutwardNo";
            this.TxtOutwardNo.Size = new System.Drawing.Size(207, 21);
            this.TxtOutwardNo.TabIndex = 442;
            this.TxtOutwardNo.DoubleClick += new System.EventHandler(this.TxtOutwardNo_DoubleClick);
            this.TxtOutwardNo.Enter += new System.EventHandler(this.TxtOutwardNo_Enter);
            this.TxtOutwardNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtOutwardNo_KeyDown);
            this.TxtOutwardNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtOutwardNo_KeyPress);
            this.TxtOutwardNo.Leave += new System.EventHandler(this.TxtOutwardNo_Leave);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(284, 36);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(78, 15);
            this.label2.TabIndex = 441;
            this.label2.Text = "Outward No :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(579, 38);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(58, 15);
            this.label5.TabIndex = 443;
            this.label5.Text = "Press F1 ";
            this.label5.Visible = false;
            // 
            // TxtVendorCode
            // 
            this.TxtVendorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVendorCode.Location = new System.Drawing.Point(547, 6);
            this.TxtVendorCode.Name = "TxtVendorCode";
            this.TxtVendorCode.Size = new System.Drawing.Size(143, 21);
            this.TxtVendorCode.TabIndex = 444;
            // 
            // _flex
            // 
            this._flex.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.Rows;
            this._flex.AllowEditing = false;
            this._flex.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this._flex.ColumnInfo = "10,1,0,0,0,130,Columns:0{Width:34;Style:\"ImageAlign:RightCenter;\";}\t";
            this._flex.DrawMode = C1.Win.C1FlexGrid.DrawModeEnum.OwnerDraw;
            this._flex.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this._flex.HighLight = C1.Win.C1FlexGrid.HighLightEnum.WithFocus;
            this._flex.Location = new System.Drawing.Point(241, 242);
            this._flex.Name = "_flex";
            this._flex.Rows.DefaultSize = 26;
            this._flex.ShowCursor = true;
            this._flex.Size = new System.Drawing.Size(364, 105);
            this._flex.StyleInfo = resources.GetString("_flex.StyleInfo");
            this._flex.TabIndex = 427;
            this._flex.Visible = false;
            this._flex.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.Office2010Black;
            // 
            // TxtTransNo
            // 
            this.TxtTransNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTransNo.Location = new System.Drawing.Point(714, 36);
            this.TxtTransNo.Name = "TxtTransNo";
            this.TxtTransNo.Size = new System.Drawing.Size(188, 21);
            this.TxtTransNo.TabIndex = 446;
            this.TxtTransNo.DoubleClick += new System.EventHandler(this.TxtTransNo_DoubleClick);
            this.TxtTransNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtTransNo_KeyDown);
            this.TxtTransNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTransNo_KeyPress);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(655, 38);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(54, 15);
            this.label6.TabIndex = 445;
            this.label6.Text = "Doc No :";
            // 
            // GateOutwardRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1299, 560);
            this.Controls.Add(this.TxtTransNo);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.TxtOutwardNo);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.DTP6);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.LblTo);
            this.Controls.Add(this.DTP5);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.LblFrom);
            this.Controls.Add(this.CmbType);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.lblhelp1);
            this.Controls.Add(this.TxtvendorName);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.GrdCustVsMon);
            this.Controls.Add(this._flex);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.lblHelp);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.LblLoc);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.TxtVendorCode);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "GateOutwardRpt";
            this.Tag = "Gate Outward Summary";
            this.Text = "Gate Outward ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.CustomerVsMonthRpt_FormClosing);
            this.Load += new System.EventHandler(this.CustomerVsMonthRpt_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CustomerVsMonthRpt_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdCustVsMon)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this._flex)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label lblHelp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblLoc;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExport;
        private C1FlexDataTree _flex;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdCustVsMon;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label lblhelp1;
        private System.Windows.Forms.TextBox TxtvendorName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DateTimePicker DTP6;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.TextBox TxtOutwardNo;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtVendorCode;
        private System.Windows.Forms.TextBox TxtTransNo;
        private System.Windows.Forms.Label label6;

    }
}