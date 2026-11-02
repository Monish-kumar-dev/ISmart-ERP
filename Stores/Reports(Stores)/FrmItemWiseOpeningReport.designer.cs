namespace SWOT_MFG
{
    partial class FrmItemWiseOpeningReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmItemWiseOpeningReport));
            this.label1 = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtRequestNo = new System.Windows.Forms.TextBox();
            this.TxtLocationname = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label4 = new System.Windows.Forms.Label();
            this.GrdStockInward = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.label6 = new System.Windows.Forms.Label();
            this.RCmpReportType = new System.Windows.Forms.ComboBox();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtJobcard = new System.Windows.Forms.TextBox();
            this.TxtReturnItemName = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.TxtReurnItem = new System.Windows.Forms.TextBox();
            this.TxtIssueItemName = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.TxtIssueitemcode = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdStockInward)).BeginInit();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(472, 77);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(70, 13);
            this.label1.TabIndex = 6781;
            this.label1.Text = "Group Code :";
            this.label1.Visible = false;
            // 
            // TxtItemName
            // 
            this.TxtItemName.AcceptsReturn = true;
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(208, 43);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(185, 21);
            this.TxtItemName.TabIndex = 6780;
            this.TxtItemName.Tag = "";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(25, 46);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(69, 15);
            this.label3.TabIndex = 6779;
            this.label3.Text = "Item Code :";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.AcceptsReturn = true;
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(99, 43);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(109, 21);
            this.TxtItemCode.TabIndex = 6778;
            this.TxtItemCode.Tag = "";
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(285, 11);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(92, 15);
            this.label7.TabIndex = 6777;
            this.label7.Text = "Location Code :";
            // 
            // TxtRequestNo
            // 
            this.TxtRequestNo.AcceptsReturn = true;
            this.TxtRequestNo.BackColor = System.Drawing.Color.White;
            this.TxtRequestNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRequestNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRequestNo.Location = new System.Drawing.Point(549, 74);
            this.TxtRequestNo.Name = "TxtRequestNo";
            this.TxtRequestNo.ReadOnly = true;
            this.TxtRequestNo.Size = new System.Drawing.Size(277, 21);
            this.TxtRequestNo.TabIndex = 6776;
            this.TxtRequestNo.Tag = "";
            this.TxtRequestNo.Visible = false;
            this.TxtRequestNo.DoubleClick += new System.EventHandler(this.TxtInspNo_DoubleClick);
            this.TxtRequestNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtInspNo_KeyDown);
            this.TxtRequestNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtInspNo_KeyPress);
            // 
            // TxtLocationname
            // 
            this.TxtLocationname.AcceptsReturn = true;
            this.TxtLocationname.BackColor = System.Drawing.Color.White;
            this.TxtLocationname.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationname.Enabled = false;
            this.TxtLocationname.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationname.Location = new System.Drawing.Point(462, 8);
            this.TxtLocationname.Name = "TxtLocationname";
            this.TxtLocationname.ReadOnly = true;
            this.TxtLocationname.Size = new System.Drawing.Size(196, 21);
            this.TxtLocationname.TabIndex = 6775;
            this.TxtLocationname.Tag = "";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.AcceptsReturn = true;
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(381, 8);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(82, 21);
            this.TxtLocationCode.TabIndex = 6774;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Components",
            "Scrap",
            "FG"});
            this.CmbType.Location = new System.Drawing.Point(97, 104);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(141, 21);
            this.CmbType.TabIndex = 6786;
            this.CmbType.Visible = false;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(53, 106);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(39, 15);
            this.label4.TabIndex = 6787;
            this.label4.Text = "Type :";
            this.label4.Visible = false;
            // 
            // GrdStockInward
            // 
            this.GrdStockInward.AllowEditing = false;
            this.GrdStockInward.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Rows;
            this.GrdStockInward.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            this.GrdStockInward.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdStockInward.AutoResize = true;
            this.GrdStockInward.BackColor = System.Drawing.Color.White;
            this.GrdStockInward.ColumnInfo = resources.GetString("GrdStockInward.ColumnInfo");
            this.GrdStockInward.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdStockInward.ForeColor = System.Drawing.Color.Black;
            this.GrdStockInward.Location = new System.Drawing.Point(4, 137);
            this.GrdStockInward.Name = "GrdStockInward";
            this.GrdStockInward.Rows.Count = 1;
            this.GrdStockInward.Rows.DefaultSize = 20;
            this.GrdStockInward.Size = new System.Drawing.Size(1205, 432);
            this.GrdStockInward.StyleInfo = resources.GetString("GrdStockInward.StyleInfo");
            this.GrdStockInward.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdStockInward.TabIndex = 6788;
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(795, 11);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(19, 20);
            this.dateTimePicker1.TabIndex = 6806;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(709, 11);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(105, 21);
            this.TxtFrom.TabIndex = 6805;
            this.TxtFrom.Tag = "";
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(941, 12);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(19, 20);
            this.dateTimePicker2.TabIndex = 6804;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(826, 13);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(27, 15);
            this.label2.TabIndex = 6803;
            this.label2.Text = "To :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(665, 13);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(42, 15);
            this.label5.TabIndex = 6802;
            this.label5.Text = "From :";
            // 
            // TxtToDate
            // 
            this.TxtToDate.BackColor = System.Drawing.Color.White;
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(855, 11);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(105, 21);
            this.TxtToDate.TabIndex = 6801;
            this.TxtToDate.Tag = "";
            this.TxtToDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToDate_KeyPress);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(1047, 5);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(76, 34);
            this.BtnExport.TabIndex = 6773;
            this.BtnExport.Text = "Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.White;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(1130, 5);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(80, 34);
            this.BtnRefresh.TabIndex = 6772;
            this.BtnRefresh.Text = "Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(966, 5);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(76, 34);
            this.BtnSubmit.TabIndex = 6771;
            this.BtnSubmit.Text = "Process";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(15, 14);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(79, 15);
            this.label6.TabIndex = 6808;
            this.label6.Text = "Report Type :";
            // 
            // RCmpReportType
            // 
            this.RCmpReportType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.RCmpReportType.FormattingEnabled = true;
            this.RCmpReportType.Items.AddRange(new object[] {
            "ItemWiseOpening",
            "JobcardWiseOpening",
            "SubcontractorWise"});
            this.RCmpReportType.Location = new System.Drawing.Point(99, 12);
            this.RCmpReportType.Name = "RCmpReportType";
            this.RCmpReportType.Size = new System.Drawing.Size(141, 21);
            this.RCmpReportType.TabIndex = 6807;
            this.RCmpReportType.SelectedIndexChanged += new System.EventHandler(this.RCmpReportType_SelectedIndexChanged);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(29, 77);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(65, 13);
            this.label8.TabIndex = 6810;
            this.label8.Text = "JobcardNo :";
            this.label8.Visible = false;
            // 
            // TxtJobcard
            // 
            this.TxtJobcard.AcceptsReturn = true;
            this.TxtJobcard.BackColor = System.Drawing.Color.White;
            this.TxtJobcard.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtJobcard.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtJobcard.Location = new System.Drawing.Point(99, 74);
            this.TxtJobcard.Name = "TxtJobcard";
            this.TxtJobcard.ReadOnly = true;
            this.TxtJobcard.Size = new System.Drawing.Size(277, 21);
            this.TxtJobcard.TabIndex = 6809;
            this.TxtJobcard.Tag = "";
            this.TxtJobcard.Visible = false;
            this.TxtJobcard.DoubleClick += new System.EventHandler(this.TxtJobcard_DoubleClick);
            this.TxtJobcard.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtJobcard_KeyDown);
            this.TxtJobcard.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtJobcard_KeyPress);
            // 
            // TxtReturnItemName
            // 
            this.TxtReturnItemName.AcceptsReturn = true;
            this.TxtReturnItemName.BackColor = System.Drawing.Color.White;
            this.TxtReturnItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtReturnItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtReturnItemName.Location = new System.Drawing.Point(654, 45);
            this.TxtReturnItemName.Name = "TxtReturnItemName";
            this.TxtReturnItemName.ReadOnly = true;
            this.TxtReturnItemName.Size = new System.Drawing.Size(185, 21);
            this.TxtReturnItemName.TabIndex = 6813;
            this.TxtReturnItemName.Tag = "";
            this.TxtReturnItemName.Visible = false;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(433, 47);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(109, 15);
            this.label9.TabIndex = 6812;
            this.label9.Text = "Return Item Code :";
            this.label9.Visible = false;
            // 
            // TxtReurnItem
            // 
            this.TxtReurnItem.AcceptsReturn = true;
            this.TxtReurnItem.BackColor = System.Drawing.Color.White;
            this.TxtReurnItem.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtReurnItem.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtReurnItem.Location = new System.Drawing.Point(549, 45);
            this.TxtReurnItem.Name = "TxtReurnItem";
            this.TxtReurnItem.ReadOnly = true;
            this.TxtReurnItem.Size = new System.Drawing.Size(109, 21);
            this.TxtReurnItem.TabIndex = 6811;
            this.TxtReurnItem.Tag = "";
            this.TxtReurnItem.Visible = false;
            this.TxtReurnItem.DoubleClick += new System.EventHandler(this.TxtReurnItem_DoubleClick);
            this.TxtReurnItem.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtReurnItem_KeyDown);
            this.TxtReurnItem.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtReurnItem_KeyPress);
            // 
            // TxtIssueItemName
            // 
            this.TxtIssueItemName.AcceptsReturn = true;
            this.TxtIssueItemName.BackColor = System.Drawing.Color.White;
            this.TxtIssueItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtIssueItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtIssueItemName.Location = new System.Drawing.Point(653, 106);
            this.TxtIssueItemName.Name = "TxtIssueItemName";
            this.TxtIssueItemName.ReadOnly = true;
            this.TxtIssueItemName.Size = new System.Drawing.Size(204, 21);
            this.TxtIssueItemName.TabIndex = 6816;
            this.TxtIssueItemName.Tag = "";
            this.TxtIssueItemName.Visible = false;
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(441, 108);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(101, 15);
            this.label10.TabIndex = 6815;
            this.label10.Text = "Issue Item Code :";
            this.label10.Visible = false;
            // 
            // TxtIssueitemcode
            // 
            this.TxtIssueitemcode.AcceptsReturn = true;
            this.TxtIssueitemcode.BackColor = System.Drawing.Color.White;
            this.TxtIssueitemcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtIssueitemcode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtIssueitemcode.Location = new System.Drawing.Point(548, 106);
            this.TxtIssueitemcode.Name = "TxtIssueitemcode";
            this.TxtIssueitemcode.ReadOnly = true;
            this.TxtIssueitemcode.Size = new System.Drawing.Size(128, 21);
            this.TxtIssueitemcode.TabIndex = 6814;
            this.TxtIssueitemcode.Tag = "";
            this.TxtIssueitemcode.Visible = false;
            this.TxtIssueitemcode.DoubleClick += new System.EventHandler(this.TxtIssueitemcode_DoubleClick);
            this.TxtIssueitemcode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtIssueitemcode_KeyDown);
            this.TxtIssueitemcode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtIssueitemcode_KeyPress);
            // 
            // FrmItemWiseOpeningReport
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1214, 575);
            this.Controls.Add(this.TxtIssueItemName);
            this.Controls.Add(this.label10);
            this.Controls.Add(this.TxtIssueitemcode);
            this.Controls.Add(this.TxtReturnItemName);
            this.Controls.Add(this.label9);
            this.Controls.Add(this.TxtReurnItem);
            this.Controls.Add(this.label8);
            this.Controls.Add(this.TxtJobcard);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.RCmpReportType);
            this.Controls.Add(this.dateTimePicker1);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.dateTimePicker2);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.TxtToDate);
            this.Controls.Add(this.GrdStockInward);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.CmbType);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtItemName);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.TxtItemCode);
            this.Controls.Add(this.label7);
            this.Controls.Add(this.TxtRequestNo);
            this.Controls.Add(this.TxtLocationname);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.BtnRefresh);
            this.Controls.Add(this.BtnSubmit);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmItemWiseOpeningReport";
            this.Tag = " Opening Report";
            this.Text = "Opening Stock ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmReceivingInspectionRpt_FormClosing);
            this.Load += new System.EventHandler(this.FrmGeneralMaterialVsIssue_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdStockInward)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.TextBox TxtRequestNo;
        private System.Windows.Forms.TextBox TxtLocationname;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label4;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdStockInward;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.ComboBox RCmpReportType;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox TxtJobcard;
        private System.Windows.Forms.TextBox TxtReturnItemName;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.TextBox TxtReurnItem;
        private System.Windows.Forms.TextBox TxtIssueItemName;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.TextBox TxtIssueitemcode;
    }
}