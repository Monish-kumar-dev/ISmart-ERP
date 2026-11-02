namespace SWOT_MFG
{
    partial class FrmMaintainenceHistory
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMaintainenceHistory));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.txtcompanyrefno = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.txtItemName = new System.Windows.Forms.TextBox();
            this.txtitemcode = new System.Windows.Forms.TextBox();
            this.LblMainGroupName = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GridnonreturnableRpt = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this._btnPrint = new System.Windows.Forms.Button();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridnonreturnableRpt)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.txtcompanyrefno);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.txtItemName);
            this.groupBox1.Controls.Add(this.txtitemcode);
            this.groupBox1.Controls.Add(this.LblMainGroupName);
            this.groupBox1.Controls.Add(this.groupBox2);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this._btnPrint);
            this.groupBox1.Controls.Add(this.btnRefresh);
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(971, 469);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = " ";
            // 
            // txtcompanyrefno
            // 
            this.txtcompanyrefno.BackColor = System.Drawing.SystemColors.Window;
            this.txtcompanyrefno.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtcompanyrefno.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtcompanyrefno.Location = new System.Drawing.Point(498, 31);
            this.txtcompanyrefno.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtcompanyrefno.MaxLength = 75;
            this.txtcompanyrefno.Name = "txtcompanyrefno";
            this.txtcompanyrefno.ReadOnly = true;
            this.txtcompanyrefno.Size = new System.Drawing.Size(218, 21);
            this.txtcompanyrefno.TabIndex = 477;
            this.txtcompanyrefno.Tag = "S Mode Of Check";
            this.txtcompanyrefno.DoubleClick += new System.EventHandler(this.txtcompanyrefno_DoubleClick);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(354, 35);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(144, 15);
            this.label2.TabIndex = 476;
            this.label2.Text = "Company ReferenceNo  :";
            // 
            // txtItemName
            // 
            this.txtItemName.BackColor = System.Drawing.SystemColors.Window;
            this.txtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtItemName.Location = new System.Drawing.Point(192, 32);
            this.txtItemName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtItemName.MaxLength = 75;
            this.txtItemName.Name = "txtItemName";
            this.txtItemName.ReadOnly = true;
            this.txtItemName.Size = new System.Drawing.Size(136, 21);
            this.txtItemName.TabIndex = 475;
            this.txtItemName.Tag = "S Mode Of Check";
            // 
            // txtitemcode
            // 
            this.txtitemcode.BackColor = System.Drawing.SystemColors.Window;
            this.txtitemcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtitemcode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtitemcode.Location = new System.Drawing.Point(108, 32);
            this.txtitemcode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtitemcode.MaxLength = 75;
            this.txtitemcode.Name = "txtitemcode";
            this.txtitemcode.ReadOnly = true;
            this.txtitemcode.Size = new System.Drawing.Size(85, 21);
            this.txtitemcode.TabIndex = 474;
            this.txtitemcode.Tag = "S Mode Of Check";
            this.txtitemcode.DoubleClick += new System.EventHandler(this.txtitemcode_DoubleClick);
            this.txtitemcode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtitemcode_KeyDown);
            this.txtitemcode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtitemcode_KeyPress);
            // 
            // LblMainGroupName
            // 
            this.LblMainGroupName.AutoSize = true;
            this.LblMainGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMainGroupName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblMainGroupName.Location = new System.Drawing.Point(33, 35);
            this.LblMainGroupName.Name = "LblMainGroupName";
            this.LblMainGroupName.Size = new System.Drawing.Size(77, 15);
            this.LblMainGroupName.TabIndex = 473;
            this.LblMainGroupName.Text = "Item Name  :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GridnonreturnableRpt);
            this.groupBox2.Location = new System.Drawing.Point(5, 80);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(959, 387);
            this.groupBox2.TabIndex = 468;
            this.groupBox2.TabStop = false;
            // 
            // GridnonreturnableRpt
            // 
            this.GridnonreturnableRpt.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GridnonreturnableRpt.AllowFiltering = true;
            this.GridnonreturnableRpt.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GridnonreturnableRpt.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GridnonreturnableRpt.AutoResize = true;
            this.GridnonreturnableRpt.BackColor = System.Drawing.Color.White;
            this.GridnonreturnableRpt.ColumnInfo = resources.GetString("GridnonreturnableRpt.ColumnInfo");
            this.GridnonreturnableRpt.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GridnonreturnableRpt.ForeColor = System.Drawing.Color.Black;
            this.GridnonreturnableRpt.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GridnonreturnableRpt.Location = new System.Drawing.Point(5, 14);
            this.GridnonreturnableRpt.MinimumSize = new System.Drawing.Size(627, 62);
            this.GridnonreturnableRpt.Name = "GridnonreturnableRpt";
            this.GridnonreturnableRpt.Rows.Count = 2;
            this.GridnonreturnableRpt.Rows.DefaultSize = 19;
            this.GridnonreturnableRpt.Rows.Fixed = 2;
            this.GridnonreturnableRpt.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.GridnonreturnableRpt.Size = new System.Drawing.Size(951, 370);
            this.GridnonreturnableRpt.StyleInfo = resources.GetString("GridnonreturnableRpt.StyleInfo");
            this.GridnonreturnableRpt.TabIndex = 461;
            this.GridnonreturnableRpt.TabStop = false;
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(738, 48);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(117, 29);
            this.BtnProcess.TabIndex = 467;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Location = new System.Drawing.Point(739, 14);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(117, 29);
            this.BtnExcelExport.TabIndex = 466;
            this.BtnExcelExport.Text = "Export to &Excel";
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Location = new System.Drawing.Point(860, 13);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(93, 29);
            this._btnPrint.TabIndex = 465;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(860, 47);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(93, 29);
            this.btnRefresh.TabIndex = 464;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // FrmMaintainenceHistory
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(967, 470);
            this.Controls.Add(this.groupBox1);
            this.Name = "FrmMaintainenceHistory";
            this.Text = "Maintainence History";
            this.Load += new System.EventHandler(this.FrmMaintainenceHistory_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GridnonreturnableRpt)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.C1FlexGrid GridnonreturnableRpt;
        private System.Windows.Forms.TextBox txtItemName;
        private System.Windows.Forms.TextBox txtitemcode;
        private System.Windows.Forms.Label LblMainGroupName;
        private System.Windows.Forms.TextBox txtcompanyrefno;
        private System.Windows.Forms.Label label2;
    }
}