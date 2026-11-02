namespace SWOT_MFG
{
    partial class FrmAdjusterDetails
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmAdjusterDetails));
            this.GrpMenu = new System.Windows.Forms.GroupBox();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.TxtRefNo = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtCusName = new System.Windows.Forms.TextBox();
            this.lblARD = new System.Windows.Forms.Label();
            this.TxtCustomerCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.cmbType = new System.Windows.Forms.ComboBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.LblTo = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblFr = new System.Windows.Forms.Label();
            this.BtnShow = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.FlexAdjuster = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.GrpMenu.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexAdjuster)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // GrpMenu
            // 
            this.GrpMenu.Controls.Add(this.btnRefresh);
            this.GrpMenu.Controls.Add(this.TxtRefNo);
            this.GrpMenu.Controls.Add(this.label2);
            this.GrpMenu.Controls.Add(this.TxtCusName);
            this.GrpMenu.Controls.Add(this.lblARD);
            this.GrpMenu.Controls.Add(this.TxtCustomerCode);
            this.GrpMenu.Controls.Add(this.label1);
            this.GrpMenu.Controls.Add(this.cmbType);
            this.GrpMenu.Controls.Add(this.DTP2);
            this.GrpMenu.Controls.Add(this.LblTo);
            this.GrpMenu.Controls.Add(this.DTP1);
            this.GrpMenu.Controls.Add(this.LblFr);
            this.GrpMenu.Controls.Add(this.BtnShow);
            this.GrpMenu.Controls.Add(this.BtnExcelExport);
            this.GrpMenu.Controls.Add(this.BtnPrint);
            this.GrpMenu.Dock = System.Windows.Forms.DockStyle.Top;
            this.GrpMenu.Location = new System.Drawing.Point(0, 0);
            this.GrpMenu.Name = "GrpMenu";
            this.GrpMenu.Size = new System.Drawing.Size(1060, 87);
            this.GrpMenu.TabIndex = 1;
            this.GrpMenu.TabStop = false;
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(971, 28);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(80, 28);
            this.btnRefresh.TabIndex = 151;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // TxtRefNo
            // 
            this.TxtRefNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRefNo.Location = new System.Drawing.Point(521, 51);
            this.TxtRefNo.Name = "TxtRefNo";
            this.TxtRefNo.Size = new System.Drawing.Size(250, 20);
            this.TxtRefNo.TabIndex = 150;
            this.TxtRefNo.TextChanged += new System.EventHandler(this.TxtRefNo_TextChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(434, 53);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(80, 13);
            this.label2.TabIndex = 149;
            this.label2.Text = "Referance No :";
            // 
            // TxtCusName
            // 
            this.TxtCusName.BackColor = System.Drawing.Color.DarkGray;
            this.TxtCusName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCusName.Location = new System.Drawing.Point(198, 49);
            this.TxtCusName.Name = "TxtCusName";
            this.TxtCusName.Size = new System.Drawing.Size(228, 20);
            this.TxtCusName.TabIndex = 148;
            this.TxtCusName.Tag = "S LocationCode";
            // 
            // lblARD
            // 
            this.lblARD.AutoSize = true;
            this.lblARD.Location = new System.Drawing.Point(6, 53);
            this.lblARD.Name = "lblARD";
            this.lblARD.Size = new System.Drawing.Size(85, 13);
            this.lblARD.TabIndex = 147;
            this.lblARD.Text = "Customer Code :";
            // 
            // TxtCustomerCode
            // 
            this.TxtCustomerCode.BackColor = System.Drawing.Color.DarkGray;
            this.TxtCustomerCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomerCode.Location = new System.Drawing.Point(93, 49);
            this.TxtCustomerCode.Name = "TxtCustomerCode";
            this.TxtCustomerCode.Size = new System.Drawing.Size(109, 20);
            this.TxtCustomerCode.TabIndex = 146;
            this.TxtCustomerCode.Tag = "";
            this.TxtCustomerCode.DoubleClick += new System.EventHandler(this.TxtCustomerCode_DoubleClick);
            this.TxtCustomerCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustomerCode_KeyDown);
            this.TxtCustomerCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustomerCode_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(54, 26);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(37, 13);
            this.label1.TabIndex = 144;
            this.label1.Text = "Type :";
            // 
            // cmbType
            // 
            this.cmbType.BackColor = System.Drawing.Color.SkyBlue;
            this.cmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbType.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.cmbType.FormattingEnabled = true;
            this.cmbType.Items.AddRange(new object[] {
            "ALL",
            "ARDWise"});
            this.cmbType.Location = new System.Drawing.Point(93, 22);
            this.cmbType.Name = "cmbType";
            this.cmbType.Size = new System.Drawing.Size(191, 21);
            this.cmbType.TabIndex = 143;
            // 
            // DTP2
            // 
            this.DTP2.CustomFormat = "dd/MMM/yyyy";
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP2.Location = new System.Drawing.Point(665, 20);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(106, 20);
            this.DTP2.TabIndex = 141;
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(633, 21);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(32, 15);
            this.LblTo.TabIndex = 142;
            this.LblTo.Text = "TO : ";
            // 
            // DTP1
            // 
            this.DTP1.CustomFormat = "dd/MMM/yyyy";
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP1.Location = new System.Drawing.Point(521, 19);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(106, 20);
            this.DTP1.TabIndex = 139;
            // 
            // LblFr
            // 
            this.LblFr.AutoSize = true;
            this.LblFr.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFr.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFr.Location = new System.Drawing.Point(466, 21);
            this.LblFr.Name = "LblFr";
            this.LblFr.Size = new System.Drawing.Size(52, 15);
            this.LblFr.TabIndex = 140;
            this.LblFr.Text = "FROM : ";
            // 
            // BtnShow
            // 
            this.BtnShow.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnShow.Image = ((System.Drawing.Image)(resources.GetObject("BtnShow.Image")));
            this.BtnShow.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnShow.Location = new System.Drawing.Point(797, 28);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(90, 28);
            this.BtnShow.TabIndex = 138;
            this.BtnShow.Text = "Show";
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(893, 28);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 137;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click_1);
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Image = ((System.Drawing.Image)(resources.GetObject("BtnPrint.Image")));
            this.BtnPrint.Location = new System.Drawing.Point(932, 28);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(33, 28);
            this.BtnPrint.TabIndex = 136;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click_1);
            // 
            // FlexAdjuster
            // 
            this.FlexAdjuster.BackColor = System.Drawing.Color.LavenderBlush;
            this.FlexAdjuster.BackColorAlternate = System.Drawing.Color.MintCream;
            this.FlexAdjuster.BackColorBkg = System.Drawing.Color.WhiteSmoke;
            this.FlexAdjuster.BackColorFixed = System.Drawing.Color.SkyBlue;
            this.FlexAdjuster.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlexAdjuster.Cols = 1;
            this.FlexAdjuster.ColumnInfo = "1,0,0,0,0,100,Columns:0{AllowSorting:False;AllowDragging:False;AllowEditing:False" +
    ";}\t";
            this.FlexAdjuster.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlexAdjuster.Ellipsis = C1.Win.C1FlexGrid.Classic.EllipsisSettings.flexEllipsisEnd;
            this.FlexAdjuster.ExtendLastCol = true;
            this.FlexAdjuster.FixedCols = 0;
            this.FlexAdjuster.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexAdjuster.ForeColorSel = System.Drawing.SystemColors.InactiveBorder;
            this.FlexAdjuster.GridColor = System.Drawing.Color.Navy;
            this.FlexAdjuster.GridColorFixed = System.Drawing.Color.MidnightBlue;
            this.FlexAdjuster.GridLinesFixed = C1.Win.C1FlexGrid.Classic.GridStyleSettings.flexGridFlat;
            this.FlexAdjuster.Location = new System.Drawing.Point(3, 16);
            this.FlexAdjuster.MergeCells = C1.Win.C1FlexGrid.Classic.MergeSettings.flexMergeFree;
            this.FlexAdjuster.Name = "FlexAdjuster";
            this.FlexAdjuster.NodeClosedPicture = null;
            this.FlexAdjuster.NodeOpenPicture = null;
            this.FlexAdjuster.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.FlexAdjuster.OutlineCol = -1;
            this.FlexAdjuster.RowHeightMin = 23;
            this.FlexAdjuster.Rows = 1;
            this.FlexAdjuster.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.FlexAdjuster.SelectionMode = C1.Win.C1FlexGrid.Classic.SelModeSettings.flexSelectionByRow;
            this.FlexAdjuster.ShowButtons = C1.Win.C1FlexGrid.ShowButtonsEnum.Always;
            this.FlexAdjuster.ShowCellLabels = true;
            this.FlexAdjuster.ShowCursor = true;
            this.FlexAdjuster.ShowSortPosition = C1.Win.C1FlexGrid.ShowSortPositionEnum.Top;
            this.FlexAdjuster.ShowThemedHeaders = C1.Win.C1FlexGrid.ShowThemedHeadersEnum.SelectedOnly;
            this.FlexAdjuster.Size = new System.Drawing.Size(1054, 431);
            this.FlexAdjuster.StyleInfo = resources.GetString("FlexAdjuster.StyleInfo");
            this.FlexAdjuster.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlexAdjuster.TabBehavior = C1.Win.C1FlexGrid.Classic.TabBehaviorSettings.flexTabCells;
            this.FlexAdjuster.TabIndex = 6;
            this.FlexAdjuster.Tree.LineColor = System.Drawing.Color.Aqua;
            this.FlexAdjuster.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.FlexAdjuster.TreeColor = System.Drawing.Color.Aqua;
            this.FlexAdjuster.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.Office2007Black;
            this.FlexAdjuster.WordWrap = true;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.FlexAdjuster);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.groupBox1.Location = new System.Drawing.Point(0, 93);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1060, 450);
            this.groupBox1.TabIndex = 7;
            this.groupBox1.TabStop = false;
            // 
            // FrmAdjusterDetails
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.LightGray;
            this.ClientSize = new System.Drawing.Size(1060, 543);
            this.Controls.Add(this.GrpMenu);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmAdjusterDetails";
            this.Text = "Adjuster Details";
            this.Load += new System.EventHandler(this.FrmAdjusterDetails_Load);
            this.GrpMenu.ResumeLayout(false);
            this.GrpMenu.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexAdjuster)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpMenu;
        private System.Windows.Forms.TextBox TxtCusName;
        private System.Windows.Forms.Label lblARD;
        private System.Windows.Forms.TextBox TxtCustomerCode;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox cmbType;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblFr;
        private System.Windows.Forms.Button BtnShow;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnPrint;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlexAdjuster;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtRefNo;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button btnRefresh;
    }
}