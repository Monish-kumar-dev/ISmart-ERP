namespace SWOT_MFG
{
    partial class FrmBudgetReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBudgetReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.Btnrefresh = new System.Windows.Forms.Button();
            this.btnHome = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.TxtDptName = new System.Windows.Forms.TextBox();
            this.TxtAccYr = new System.Windows.Forms.TextBox();
            this.TxtDptCode = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GrdbudgetRpt = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdbudgetRpt)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.Btnrefresh);
            this.groupBox1.Controls.Add(this.btnHome);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.TxtDptName);
            this.groupBox1.Controls.Add(this.TxtAccYr);
            this.groupBox1.Controls.Add(this.TxtDptCode);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1008, 58);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // Btnrefresh
            // 
            this.Btnrefresh.BackColor = System.Drawing.SystemColors.Control;
            this.Btnrefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.Btnrefresh.ForeColor = System.Drawing.Color.Black;
            this.Btnrefresh.Location = new System.Drawing.Point(742, 21);
            this.Btnrefresh.Name = "Btnrefresh";
            this.Btnrefresh.Size = new System.Drawing.Size(68, 25);
            this.Btnrefresh.TabIndex = 472;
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
            this.btnHome.Location = new System.Drawing.Point(651, 21);
            this.btnHome.Name = "btnHome";
            this.btnHome.Size = new System.Drawing.Size(82, 25);
            this.btnHome.TabIndex = 470;
            this.btnHome.Text = "&Process";
            this.btnHome.UseVisualStyleBackColor = false;
            this.btnHome.Click += new System.EventHandler(this.btnHome_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(816, 21);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(68, 25);
            this.BtnExport.TabIndex = 471;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // TxtDptName
            // 
            this.TxtDptName.Location = new System.Drawing.Point(180, 24);
            this.TxtDptName.Name = "TxtDptName";
            this.TxtDptName.Size = new System.Drawing.Size(176, 20);
            this.TxtDptName.TabIndex = 4;
            // 
            // TxtAccYr
            // 
            this.TxtAccYr.Enabled = false;
            this.TxtAccYr.Location = new System.Drawing.Point(462, 23);
            this.TxtAccYr.Name = "TxtAccYr";
            this.TxtAccYr.ReadOnly = true;
            this.TxtAccYr.Size = new System.Drawing.Size(111, 20);
            this.TxtAccYr.TabIndex = 3;
            // 
            // TxtDptCode
            // 
            this.TxtDptCode.Location = new System.Drawing.Point(86, 24);
            this.TxtDptCode.Name = "TxtDptCode";
            this.TxtDptCode.Size = new System.Drawing.Size(100, 20);
            this.TxtDptCode.TabIndex = 2;
            this.TxtDptCode.DoubleClick += new System.EventHandler(this.TxtDptCode_DoubleClick);
            this.TxtDptCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDptCode_KeyDown);
            this.TxtDptCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDptCode_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(402, 26);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(57, 13);
            this.label2.TabIndex = 1;
            this.label2.Text = "Acc Year :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(15, 28);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(68, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "Department :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdbudgetRpt);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 58);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1008, 348);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GrdbudgetRpt
            // 
            this.GrdbudgetRpt.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.Both;
            this.GrdbudgetRpt.AllowEditing = false;
            this.GrdbudgetRpt.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdbudgetRpt.AutoGenerateColumns = false;
            this.GrdbudgetRpt.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.GrdbudgetRpt.BackColor = System.Drawing.Color.White;
            this.GrdbudgetRpt.ColumnInfo = resources.GetString("GrdbudgetRpt.ColumnInfo");
            this.GrdbudgetRpt.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdbudgetRpt.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdbudgetRpt.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdbudgetRpt.Location = new System.Drawing.Point(3, 16);
            this.GrdbudgetRpt.Name = "GrdbudgetRpt";
            this.GrdbudgetRpt.NewRowWatermark = "Click to add new row";
            this.GrdbudgetRpt.Rows.Count = 3;
            this.GrdbudgetRpt.Rows.DefaultSize = 20;
            this.GrdbudgetRpt.Rows.Fixed = 3;
            this.GrdbudgetRpt.ScrollOptions = ((C1.Win.C1FlexGrid.ScrollFlags)((C1.Win.C1FlexGrid.ScrollFlags.DelayedScroll | C1.Win.C1FlexGrid.ScrollFlags.ShowScrollTips)));
            this.GrdbudgetRpt.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.GrdbudgetRpt.ShowCellLabels = true;
            this.GrdbudgetRpt.ShowCursor = true;
            this.GrdbudgetRpt.Size = new System.Drawing.Size(1002, 329);
            this.GrdbudgetRpt.StyleInfo = resources.GetString("GrdbudgetRpt.StyleInfo");
            this.GrdbudgetRpt.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdbudgetRpt.TabIndex = 463;
            this.GrdbudgetRpt.TabStop = false;
            this.GrdbudgetRpt.Tree.LineColor = System.Drawing.Color.Black;
            // 
            // FrmBudgetReport
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1008, 406);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmBudgetReport";
            this.Tag = "Budget Report";
            this.Text = "Budget";
            this.Load += new System.EventHandler(this.FrmBudgetReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdbudgetRpt)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.TextBox TxtAccYr;
        private System.Windows.Forms.TextBox TxtDptCode;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdbudgetRpt;
        private System.Windows.Forms.TextBox TxtDptName;
        private System.Windows.Forms.Button Btnrefresh;
        private System.Windows.Forms.Button btnHome;
        private System.Windows.Forms.Button BtnExport;
    }
}