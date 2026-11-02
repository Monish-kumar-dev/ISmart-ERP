namespace SWOT_MFG
{
    partial class FrmDailywiseRejection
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmDailywiseRejection));
            this.GrdRejection = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.ChkRejAll = new System.Windows.Forms.CheckBox();
            this.label4 = new System.Windows.Forms.Label();
            this.ChkListRejType = new System.Windows.Forms.CheckedListBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.txtFromDate = new System.Windows.Forms.TextBox();
            this.label13 = new System.Windows.Forms.Label();
            this.label14 = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.CmbRType = new System.Windows.Forms.ComboBox();
            this.ChktypeAll = new System.Windows.Forms.CheckBox();
            this.label3 = new System.Windows.Forms.Label();
            this.ChkListType = new System.Windows.Forms.CheckedListBox();
            this.Btnrefresh = new System.Windows.Forms.Button();
            this.btnHome = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.LblYear = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRejection)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.SuspendLayout();
            // 
            // GrdRejection
            // 
            this.GrdRejection.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdRejection.AllowEditing = false;
            this.GrdRejection.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdRejection.AutoGenerateColumns = false;
            this.GrdRejection.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.GrdRejection.ColumnInfo = "0,0,0,0,0,100,Columns:";
            this.GrdRejection.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdRejection.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdRejection.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdRejection.Location = new System.Drawing.Point(3, 16);
            this.GrdRejection.Name = "GrdRejection";
            this.GrdRejection.NewRowWatermark = "Click to add new row";
            this.GrdRejection.Rows.Count = 0;
            this.GrdRejection.Rows.DefaultSize = 20;
            this.GrdRejection.Rows.Fixed = 0;
            this.GrdRejection.ScrollOptions = ((C1.Win.C1FlexGrid.ScrollFlags)((C1.Win.C1FlexGrid.ScrollFlags.DelayedScroll | C1.Win.C1FlexGrid.ScrollFlags.ShowScrollTips)));
            this.GrdRejection.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.GrdRejection.ShowCellLabels = true;
            this.GrdRejection.ShowCursor = true;
            this.GrdRejection.Size = new System.Drawing.Size(1173, 381);
            this.GrdRejection.StyleInfo = resources.GetString("GrdRejection.StyleInfo");
            this.GrdRejection.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdRejection.TabIndex = 463;
            this.GrdRejection.TabStop = false;
            this.GrdRejection.Tree.LineColor = System.Drawing.Color.Black;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.ChkRejAll);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.ChkListRejType);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtToDate);
            this.groupBox1.Controls.Add(this.txtFromDate);
            this.groupBox1.Controls.Add(this.label13);
            this.groupBox1.Controls.Add(this.label14);
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.CmbRType);
            this.groupBox1.Controls.Add(this.ChktypeAll);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.ChkListType);
            this.groupBox1.Controls.Add(this.Btnrefresh);
            this.groupBox1.Controls.Add(this.btnHome);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.TxtYear);
            this.groupBox1.Controls.Add(this.LblYear);
            this.groupBox1.Controls.Add(this.CmbMonth);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1179, 84);
            this.groupBox1.TabIndex = 464;
            this.groupBox1.TabStop = false;
            // 
            // ChkRejAll
            // 
            this.ChkRejAll.AutoSize = true;
            this.ChkRejAll.Location = new System.Drawing.Point(431, 59);
            this.ChkRejAll.Name = "ChkRejAll";
            this.ChkRejAll.Size = new System.Drawing.Size(37, 17);
            this.ChkRejAll.TabIndex = 6846;
            this.ChkRejAll.Text = "All";
            this.ChkRejAll.UseVisualStyleBackColor = true;
            this.ChkRejAll.CheckedChanged += new System.EventHandler(this.ChkRejAll_CheckedChanged);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(411, 42);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(57, 14);
            this.label4.TabIndex = 6844;
            this.label4.Text = "Rej Type :";
            // 
            // ChkListRejType
            // 
            this.ChkListRejType.FormattingEnabled = true;
            this.ChkListRejType.Items.AddRange(new object[] {
            "Scrap",
            "Rework",
            "Both"});
            this.ChkListRejType.Location = new System.Drawing.Point(473, 43);
            this.ChkListRejType.Name = "ChkListRejType";
            this.ChkListRejType.ScrollAlwaysVisible = true;
            this.ChkListRejType.Size = new System.Drawing.Size(118, 34);
            this.ChkListRejType.TabIndex = 6845;
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(399, 13);
            this.DTP2.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 21);
            this.DTP2.TabIndex = 6843;
            this.DTP2.Visible = false;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(273, 12);
            this.DTP1.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 6842;
            this.DTP1.Visible = false;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtToDate
            // 
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(329, 13);
            this.TxtToDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(71, 21);
            this.TxtToDate.TabIndex = 6841;
            this.TxtToDate.Visible = false;
            // 
            // txtFromDate
            // 
            this.txtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtFromDate.Location = new System.Drawing.Point(205, 12);
            this.txtFromDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtFromDate.Name = "txtFromDate";
            this.txtFromDate.Size = new System.Drawing.Size(69, 21);
            this.txtFromDate.TabIndex = 6840;
            this.txtFromDate.Visible = false;
            this.txtFromDate.TextChanged += new System.EventHandler(this.txtFromDate_TextChanged);
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.Location = new System.Drawing.Point(299, 14);
            this.label13.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(27, 15);
            this.label13.TabIndex = 6839;
            this.label13.Text = "To :";
            this.label13.Visible = false;
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.Location = new System.Drawing.Point(161, 14);
            this.label14.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(42, 15);
            this.label14.TabIndex = 6838;
            this.label14.Text = "From :";
            this.label14.Visible = false;
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Location = new System.Drawing.Point(8, 14);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(37, 13);
            this.label12.TabIndex = 6837;
            this.label12.Text = "Type :";
            // 
            // CmbRType
            // 
            this.CmbRType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbRType.FormattingEnabled = true;
            this.CmbRType.Items.AddRange(new object[] {
            "Month Wise",
            "Day Wise"});
            this.CmbRType.Location = new System.Drawing.Point(48, 11);
            this.CmbRType.Name = "CmbRType";
            this.CmbRType.Size = new System.Drawing.Size(106, 21);
            this.CmbRType.TabIndex = 6836;
            this.CmbRType.SelectedIndexChanged += new System.EventHandler(this.CmbRType_SelectedIndexChanged);
            // 
            // ChktypeAll
            // 
            this.ChktypeAll.AutoSize = true;
            this.ChktypeAll.Location = new System.Drawing.Point(706, 42);
            this.ChktypeAll.Name = "ChktypeAll";
            this.ChktypeAll.Size = new System.Drawing.Size(37, 17);
            this.ChktypeAll.TabIndex = 6811;
            this.ChktypeAll.Text = "All";
            this.ChktypeAll.UseVisualStyleBackColor = true;
            this.ChktypeAll.CheckedChanged += new System.EventHandler(this.ChktypeAll_CheckedChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(709, 16);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(34, 14);
            this.label3.TabIndex = 6809;
            this.label3.Text = "Type:";
            // 
            // ChkListType
            // 
            this.ChkListType.FormattingEnabled = true;
            this.ChkListType.Items.AddRange(new object[] {
            "Final Inspection",
            "Inprocess Inspection",
            "SubContractor Inspection"});
            this.ChkListType.Location = new System.Drawing.Point(751, 12);
            this.ChkListType.Name = "ChkListType";
            this.ChkListType.ScrollAlwaysVisible = true;
            this.ChkListType.Size = new System.Drawing.Size(172, 49);
            this.ChkListType.TabIndex = 6810;
            // 
            // Btnrefresh
            // 
            this.Btnrefresh.BackColor = System.Drawing.SystemColors.Control;
            this.Btnrefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.Btnrefresh.ForeColor = System.Drawing.Color.Black;
            this.Btnrefresh.Location = new System.Drawing.Point(1021, 24);
            this.Btnrefresh.Name = "Btnrefresh";
            this.Btnrefresh.Size = new System.Drawing.Size(68, 25);
            this.Btnrefresh.TabIndex = 500;
            this.Btnrefresh.Text = "&Refresh";
            this.Btnrefresh.UseVisualStyleBackColor = false;
            this.Btnrefresh.Click += new System.EventHandler(this.Btnrefresh_Click);
            // 
            // btnHome
            // 
            this.btnHome.BackColor = System.Drawing.SystemColors.Control;
            this.btnHome.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnHome.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnHome.ForeColor = System.Drawing.Color.Black;
            this.btnHome.Location = new System.Drawing.Point(930, 24);
            this.btnHome.Name = "btnHome";
            this.btnHome.Size = new System.Drawing.Size(82, 25);
            this.btnHome.TabIndex = 498;
            this.btnHome.Text = "&Process";
            this.btnHome.UseVisualStyleBackColor = false;
            this.btnHome.Click += new System.EventHandler(this.btnHome_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1099, 24);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(68, 25);
            this.BtnExport.TabIndex = 499;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(642, 13);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(65, 21);
            this.TxtYear.TabIndex = 496;
            this.TxtYear.Tag = "N Year";
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(600, 16);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(38, 15);
            this.LblYear.TabIndex = 497;
            this.LblYear.Text = "Year :";
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "January",
            "February",
            "March",
            "April",
            "May",
            "June",
            "July",
            "August",
            "September",
            "October",
            "November",
            "December"});
            this.CmbMonth.Location = new System.Drawing.Point(470, 13);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(125, 23);
            this.CmbMonth.TabIndex = 494;
            this.CmbMonth.Tag = "S Month";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(424, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(43, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "Month :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdRejection);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 84);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1179, 400);
            this.groupBox2.TabIndex = 465;
            this.groupBox2.TabStop = false;
            // 
            // FrmDailywiseRejection
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1179, 484);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmDailywiseRejection";
            this.Tag = "Day Wise Rejection";
            this.Text = "Day Wise Rejection";
            this.Load += new System.EventHandler(this.FrmDailywiseRejection_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdRejection)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GrdRejection;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.Button Btnrefresh;
        private System.Windows.Forms.Button btnHome;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.CheckBox ChktypeAll;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.CheckedListBox ChkListType;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.TextBox txtFromDate;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.ComboBox CmbRType;
        private System.Windows.Forms.CheckBox ChkRejAll;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.CheckedListBox ChkListRejType;
    }
}