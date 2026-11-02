namespace SWOT_MFG
{
    partial class FrmProcessDayWiseMIS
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProcessDayWiseMIS));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblF1Help = new System.Windows.Forms.Label();
            this.TxtItemcode = new System.Windows.Forms.TextBox();
            this.LblScCode = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.button2 = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.ChkCategoryAll = new System.Windows.Forms.CheckBox();
            this.LblEntryNo = new System.Windows.Forms.Label();
            this.ChkListCategory = new System.Windows.Forms.CheckedListBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.LblTo = new System.Windows.Forms.Label();
            this.cmbType = new System.Windows.Forms.ComboBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblFr = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlexProcess = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexProcess)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.LblS1);
            this.groupBox1.Controls.Add(this.LblMandatory);
            this.groupBox1.Controls.Add(this.LblF1Help);
            this.groupBox1.Controls.Add(this.TxtItemcode);
            this.groupBox1.Controls.Add(this.LblScCode);
            this.groupBox1.Controls.Add(this.button1);
            this.groupBox1.Controls.Add(this.button2);
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.ChkCategoryAll);
            this.groupBox1.Controls.Add(this.LblEntryNo);
            this.groupBox1.Controls.Add(this.ChkListCategory);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.LblTo);
            this.groupBox1.Controls.Add(this.cmbType);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.LblFr);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1027, 90);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(372, 58);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 124182;
            this.LblS1.Text = "*";
            this.LblS1.Visible = false;
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(895, 68);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(126, 18);
            this.LblMandatory.TabIndex = 124181;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // LblF1Help
            // 
            this.LblF1Help.AutoSize = true;
            this.LblF1Help.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF1Help.ForeColor = System.Drawing.Color.Blue;
            this.LblF1Help.Location = new System.Drawing.Point(392, 58);
            this.LblF1Help.Name = "LblF1Help";
            this.LblF1Help.Size = new System.Drawing.Size(55, 15);
            this.LblF1Help.TabIndex = 124180;
            this.LblF1Help.Text = "Press F1";
            this.LblF1Help.Visible = false;
            // 
            // TxtItemcode
            // 
            this.TxtItemcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemcode.Location = new System.Drawing.Point(86, 56);
            this.TxtItemcode.Name = "TxtItemcode";
            this.TxtItemcode.Size = new System.Drawing.Size(282, 20);
            this.TxtItemcode.TabIndex = 124179;
            this.TxtItemcode.Visible = false;
            this.TxtItemcode.DoubleClick += new System.EventHandler(this.TxtItemcode_DoubleClick);
            this.TxtItemcode.Enter += new System.EventHandler(this.TxtItemcode_Enter);
            this.TxtItemcode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemcode_KeyDown);
            this.TxtItemcode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemcode_KeyPress);
            this.TxtItemcode.Leave += new System.EventHandler(this.TxtItemcode_Leave);
            // 
            // LblScCode
            // 
            this.LblScCode.AutoSize = true;
            this.LblScCode.Location = new System.Drawing.Point(29, 59);
            this.LblScCode.Name = "LblScCode";
            this.LblScCode.Size = new System.Drawing.Size(51, 13);
            this.LblScCode.TabIndex = 124178;
            this.LblScCode.Text = "Process :";
            this.LblScCode.Visible = false;
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.Location = new System.Drawing.Point(934, 31);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(80, 28);
            this.button1.TabIndex = 6815;
            this.button1.Text = "&Refresh";
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // button2
            // 
            this.button2.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button2.Image = ((System.Drawing.Image)(resources.GetObject("button2.Image")));
            this.button2.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button2.Location = new System.Drawing.Point(760, 31);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(90, 28);
            this.button2.TabIndex = 6814;
            this.button2.Text = "Show";
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(856, 31);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 6813;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Image = ((System.Drawing.Image)(resources.GetObject("BtnPrint.Image")));
            this.BtnPrint.Location = new System.Drawing.Point(895, 31);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(33, 28);
            this.BtnPrint.TabIndex = 6812;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // ChkCategoryAll
            // 
            this.ChkCategoryAll.AutoSize = true;
            this.ChkCategoryAll.Location = new System.Drawing.Point(867, 83);
            this.ChkCategoryAll.Name = "ChkCategoryAll";
            this.ChkCategoryAll.Size = new System.Drawing.Size(37, 17);
            this.ChkCategoryAll.TabIndex = 6811;
            this.ChkCategoryAll.Text = "All";
            this.ChkCategoryAll.UseVisualStyleBackColor = true;
            this.ChkCategoryAll.Visible = false;
            this.ChkCategoryAll.CheckedChanged += new System.EventHandler(this.ChkCategoryAll_CheckedChanged);
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.Location = new System.Drawing.Point(837, 86);
            this.LblEntryNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(67, 14);
            this.LblEntryNo.TabIndex = 6809;
            this.LblEntryNo.Text = "Operation :";
            this.LblEntryNo.Visible = false;
            // 
            // ChkListCategory
            // 
            this.ChkListCategory.FormattingEnabled = true;
            this.ChkListCategory.Location = new System.Drawing.Point(823, 78);
            this.ChkListCategory.Name = "ChkListCategory";
            this.ChkListCategory.ScrollAlwaysVisible = true;
            this.ChkListCategory.Size = new System.Drawing.Size(191, 19);
            this.ChkListCategory.TabIndex = 6810;
            this.ChkListCategory.Visible = false;
            // 
            // DTP2
            // 
            this.DTP2.CustomFormat = "dd/MMM/yyyy";
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP2.Location = new System.Drawing.Point(605, 19);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(106, 20);
            this.DTP2.TabIndex = 145;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(41, 17);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(39, 15);
            this.label1.TabIndex = 146;
            this.label1.Text = "Type :";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(574, 21);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(30, 15);
            this.LblTo.TabIndex = 146;
            this.LblTo.Text = "To : ";
            // 
            // cmbType
            // 
            this.cmbType.BackColor = System.Drawing.Color.SkyBlue;
            this.cmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbType.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.cmbType.FormattingEnabled = true;
            this.cmbType.Items.AddRange(new object[] {
            "PROCESS WISE",
            "DAY WISE"});
            this.cmbType.Location = new System.Drawing.Point(86, 15);
            this.cmbType.Name = "cmbType";
            this.cmbType.Size = new System.Drawing.Size(191, 21);
            this.cmbType.TabIndex = 145;
            this.cmbType.SelectedIndexChanged += new System.EventHandler(this.cmbType_SelectedIndexChanged);
            // 
            // DTP1
            // 
            this.DTP1.CustomFormat = "dd/MMM/yyyy";
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP1.Location = new System.Drawing.Point(392, 18);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(106, 20);
            this.DTP1.TabIndex = 143;
            // 
            // LblFr
            // 
            this.LblFr.AutoSize = true;
            this.LblFr.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFr.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFr.Location = new System.Drawing.Point(345, 19);
            this.LblFr.Name = "LblFr";
            this.LblFr.Size = new System.Drawing.Size(45, 15);
            this.LblFr.TabIndex = 144;
            this.LblFr.Text = "From : ";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FlexProcess);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 90);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1027, 454);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FlexProcess
            // 
            this.FlexProcess.BackColor = System.Drawing.Color.LavenderBlush;
            this.FlexProcess.BackColorAlternate = System.Drawing.Color.MintCream;
            this.FlexProcess.BackColorBkg = System.Drawing.Color.WhiteSmoke;
            this.FlexProcess.BackColorFixed = System.Drawing.Color.NavajoWhite;
            this.FlexProcess.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlexProcess.Cols = 1;
            this.FlexProcess.ColumnInfo = "1,0,0,0,0,100,Columns:0{AllowSorting:False;AllowDragging:False;AllowEditing:False" +
    ";Style:\"Margins:1, 0, 0, 0;TextEffect:Flat;TextDirection:Normal;Trimming:Ellipsi" +
    "sCharacter;WordWrap:True;\";}\t";
            this.FlexProcess.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlexProcess.Ellipsis = C1.Win.C1FlexGrid.Classic.EllipsisSettings.flexEllipsisEnd;
            this.FlexProcess.ExtendLastCol = true;
            this.FlexProcess.FixedCols = 0;
            this.FlexProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexProcess.ForeColorSel = System.Drawing.SystemColors.InactiveBorder;
            this.FlexProcess.GridColor = System.Drawing.Color.Navy;
            this.FlexProcess.GridColorFixed = System.Drawing.Color.MidnightBlue;
            this.FlexProcess.GridLinesFixed = C1.Win.C1FlexGrid.Classic.GridStyleSettings.flexGridFlat;
            this.FlexProcess.Location = new System.Drawing.Point(3, 16);
            this.FlexProcess.MergeCells = C1.Win.C1FlexGrid.Classic.MergeSettings.flexMergeFree;
            this.FlexProcess.Name = "FlexProcess";
            this.FlexProcess.NodeClosedPicture = null;
            this.FlexProcess.NodeOpenPicture = null;
            this.FlexProcess.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.FlexProcess.OutlineCol = -1;
            this.FlexProcess.RowHeightMin = 23;
            this.FlexProcess.Rows = 1;
            this.FlexProcess.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.FlexProcess.SelectionMode = C1.Win.C1FlexGrid.Classic.SelModeSettings.flexSelectionByRow;
            this.FlexProcess.ShowButtons = C1.Win.C1FlexGrid.ShowButtonsEnum.Always;
            this.FlexProcess.ShowCellLabels = true;
            this.FlexProcess.ShowCursor = true;
            this.FlexProcess.ShowSortPosition = C1.Win.C1FlexGrid.ShowSortPositionEnum.Top;
            this.FlexProcess.ShowThemedHeaders = C1.Win.C1FlexGrid.ShowThemedHeadersEnum.SelectedOnly;
            this.FlexProcess.Size = new System.Drawing.Size(1021, 435);
            this.FlexProcess.StyleInfo = resources.GetString("FlexProcess.StyleInfo");
            this.FlexProcess.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlexProcess.TabBehavior = C1.Win.C1FlexGrid.Classic.TabBehaviorSettings.flexTabCells;
            this.FlexProcess.TabIndex = 7;
            this.FlexProcess.Tree.LineColor = System.Drawing.Color.Aqua;
            this.FlexProcess.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.FlexProcess.TreeColor = System.Drawing.Color.Aqua;
            this.FlexProcess.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.Office2007Black;
            this.FlexProcess.WordWrap = true;
            this.FlexProcess.Click += new System.EventHandler(this.FlexAdjuster_Click);
            // 
            // FrmProcessDayWiseMIS
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.LightGray;
            this.ClientSize = new System.Drawing.Size(1027, 544);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProcessDayWiseMIS";
            this.Tag = "Day Wise Process";
            this.Text = "Day Wise Process";
            this.Load += new System.EventHandler(this.FrmProcessDayWiseMIS_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlexProcess)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlexProcess;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox cmbType;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblFr;
        private System.Windows.Forms.CheckBox ChkCategoryAll;
        private System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.CheckedListBox ChkListCategory;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Label LblF1Help;
        private System.Windows.Forms.TextBox TxtItemcode;
        private System.Windows.Forms.Label LblScCode;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label LblS1;
    }
}