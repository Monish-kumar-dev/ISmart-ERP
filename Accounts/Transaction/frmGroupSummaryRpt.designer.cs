namespace SWOT_MFG
{
    partial class frmGroupSummaryRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(frmGroupSummaryRpt));
            this.grpOpt = new System.Windows.Forms.GroupBox();
            this.label2 = new System.Windows.Forms.Label();
            this.lblFromDate = new System.Windows.Forms.Label();
            this.dtpToDate = new System.Windows.Forms.DateTimePicker();
            this.dtpFromDate = new System.Windows.Forms.DateTimePicker();
            this.btnExport = new System.Windows.Forms.Button();
            this.btnShow = new System.Windows.Forms.Button();
            this.txtName = new System.Windows.Forms.TextBox();
            this.txtCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.grpMain = new System.Windows.Forms.GroupBox();
            this.FlexGrpSum = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.grpOpt.SuspendLayout();
            this.grpMain.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexGrpSum)).BeginInit();
            this.SuspendLayout();
            // 
            // grpOpt
            // 
            this.grpOpt.Controls.Add(this.label2);
            this.grpOpt.Controls.Add(this.lblFromDate);
            this.grpOpt.Controls.Add(this.dtpToDate);
            this.grpOpt.Controls.Add(this.dtpFromDate);
            this.grpOpt.Controls.Add(this.btnExport);
            this.grpOpt.Controls.Add(this.btnShow);
            this.grpOpt.Controls.Add(this.txtName);
            this.grpOpt.Controls.Add(this.txtCode);
            this.grpOpt.Controls.Add(this.label1);
            this.grpOpt.Dock = System.Windows.Forms.DockStyle.Top;
            this.grpOpt.Location = new System.Drawing.Point(0, 0);
            this.grpOpt.Name = "grpOpt";
            this.grpOpt.Size = new System.Drawing.Size(1242, 53);
            this.grpOpt.TabIndex = 0;
            this.grpOpt.TabStop = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(199, 17);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(21, 15);
            this.label2.TabIndex = 13;
            this.label2.Text = "To";
            // 
            // lblFromDate
            // 
            this.lblFromDate.AutoSize = true;
            this.lblFromDate.Location = new System.Drawing.Point(13, 19);
            this.lblFromDate.Name = "lblFromDate";
            this.lblFromDate.Size = new System.Drawing.Size(36, 15);
            this.lblFromDate.TabIndex = 12;
            this.lblFromDate.Text = "From";
            // 
            // dtpToDate
            // 
            this.dtpToDate.CustomFormat = "dd-MMM-yyyy";
            this.dtpToDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dtpToDate.Location = new System.Drawing.Point(225, 14);
            this.dtpToDate.Name = "dtpToDate";
            this.dtpToDate.Size = new System.Drawing.Size(118, 21);
            this.dtpToDate.TabIndex = 11;
            // 
            // dtpFromDate
            // 
            this.dtpFromDate.CustomFormat = "dd-MMM-yyyy";
            this.dtpFromDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dtpFromDate.Location = new System.Drawing.Point(66, 14);
            this.dtpFromDate.Name = "dtpFromDate";
            this.dtpFromDate.Size = new System.Drawing.Size(118, 21);
            this.dtpFromDate.TabIndex = 10;
            // 
            // btnExport
            // 
            this.btnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnExport.Image = ((System.Drawing.Image)(resources.GetObject("btnExport.Image")));
            this.btnExport.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.btnExport.Location = new System.Drawing.Point(935, 13);
            this.btnExport.Name = "btnExport";
            this.btnExport.Size = new System.Drawing.Size(92, 29);
            this.btnExport.TabIndex = 9;
            this.btnExport.Text = "Export";
            this.btnExport.UseVisualStyleBackColor = true;
            this.btnExport.Click += new System.EventHandler(this.btnExport_Click);
            // 
            // btnShow
            // 
            this.btnShow.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnShow.Image = ((System.Drawing.Image)(resources.GetObject("btnShow.Image")));
            this.btnShow.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.btnShow.Location = new System.Drawing.Point(830, 13);
            this.btnShow.Name = "btnShow";
            this.btnShow.Size = new System.Drawing.Size(93, 29);
            this.btnShow.TabIndex = 8;
            this.btnShow.Text = "Show";
            this.btnShow.UseVisualStyleBackColor = true;
            this.btnShow.Click += new System.EventHandler(this.btnShow_Click);
            // 
            // txtName
            // 
            this.txtName.Location = new System.Drawing.Point(401, 17);
            this.txtName.Name = "txtName";
            this.txtName.Size = new System.Drawing.Size(418, 21);
            this.txtName.TabIndex = 6;
            this.txtName.DoubleClick += new System.EventHandler(this.txtName_DoubleClick);
            this.txtName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtName_KeyDown);
            // 
            // txtCode
            // 
            this.txtCode.Location = new System.Drawing.Point(401, 17);
            this.txtCode.Name = "txtCode";
            this.txtCode.Size = new System.Drawing.Size(93, 21);
            this.txtCode.TabIndex = 5;
            this.txtCode.TextChanged += new System.EventHandler(this.txtCode_TextChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(356, 18);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(41, 15);
            this.label1.TabIndex = 0;
            this.label1.Text = "Group";
            // 
            // grpMain
            // 
            this.grpMain.Controls.Add(this.FlexGrpSum);
            this.grpMain.Dock = System.Windows.Forms.DockStyle.Fill;
            this.grpMain.Location = new System.Drawing.Point(0, 53);
            this.grpMain.Name = "grpMain";
            this.grpMain.Size = new System.Drawing.Size(1242, 520);
            this.grpMain.TabIndex = 1;
            this.grpMain.TabStop = false;
            // 
            // FlexGrpSum
            // 
            this.FlexGrpSum.AllowFiltering = true;
            this.FlexGrpSum.BackColorBkg = System.Drawing.Color.WhiteSmoke;
            this.FlexGrpSum.BackColorFixed = System.Drawing.Color.Lavender;
            this.FlexGrpSum.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlexGrpSum.Cols = 1;
            this.FlexGrpSum.ColumnInfo = "1,0,0,0,0,95,Columns:";
            this.FlexGrpSum.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlexGrpSum.ExtendLastCol = true;
            this.FlexGrpSum.FixedCols = 0;
            this.FlexGrpSum.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.FlexGrpSum.GridColor = System.Drawing.Color.Silver;
            this.FlexGrpSum.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlexGrpSum.Location = new System.Drawing.Point(3, 17);
            this.FlexGrpSum.Name = "FlexGrpSum";
            this.FlexGrpSum.NodeClosedPicture = null;
            this.FlexGrpSum.NodeOpenPicture = null;
            this.FlexGrpSum.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.FlexGrpSum.OutlineCol = -1;
            this.FlexGrpSum.RowHeightMin = 22;
            this.FlexGrpSum.Rows = 1;
            this.FlexGrpSum.ShowCellLabels = true;
            this.FlexGrpSum.Size = new System.Drawing.Size(1236, 500);
            this.FlexGrpSum.StyleInfo = resources.GetString("FlexGrpSum.StyleInfo");
            this.FlexGrpSum.TabIndex = 6;
            this.FlexGrpSum.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.None;
            this.FlexGrpSum.TreeColor = System.Drawing.Color.DarkGray;
            this.FlexGrpSum.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlexGrpSum_KeyDown);
            // 
            // frmGroupSummaryRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1242, 573);
            this.Controls.Add(this.grpMain);
            this.Controls.Add(this.grpOpt);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Name = "frmGroupSummaryRpt";
            this.Text = "Group Wise Summary";
            this.Load += new System.EventHandler(this.frmGroupSummaryRpt_Load);
            this.grpOpt.ResumeLayout(false);
            this.grpOpt.PerformLayout();
            this.grpMain.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlexGrpSum)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox grpOpt;
        private System.Windows.Forms.TextBox txtName;
        private System.Windows.Forms.TextBox txtCode;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button btnExport;
        private System.Windows.Forms.Button btnShow;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label lblFromDate;
        private System.Windows.Forms.DateTimePicker dtpToDate;
        private System.Windows.Forms.DateTimePicker dtpFromDate;
        private System.Windows.Forms.GroupBox grpMain;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlexGrpSum;
    }
}