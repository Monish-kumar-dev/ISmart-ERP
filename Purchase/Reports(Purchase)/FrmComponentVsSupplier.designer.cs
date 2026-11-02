namespace SWOT_MFG
{
    partial class FrmComponentVsSupplier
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmComponentVsSupplier));
            this.GrdCom = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.CmbCom = new System.Windows.Forms.ComboBox();
            this.lblvend = new System.Windows.Forms.Label();
            this.BtnExport = new System.Windows.Forms.Button();
            this.LblF11 = new System.Windows.Forms.Label();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.CmbExport = new System.Windows.Forms.ComboBox();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.txtVendorName = new System.Windows.Forms.TextBox();
            this.txtVendorCode = new System.Windows.Forms.TextBox();
            this.txtItemCode = new System.Windows.Forms.TextBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.panel1 = new System.Windows.Forms.Panel();
            this.GridTrade = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label4 = new System.Windows.Forms.Label();
            this.LblF12 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCom)).BeginInit();
            this.panel1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridTrade)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // GrdCom
            // 
            this.GrdCom.BackColor = System.Drawing.Color.White;
            this.GrdCom.ColumnInfo = resources.GetString("GrdCom.ColumnInfo");
            this.GrdCom.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdCom.ForeColor = System.Drawing.Color.Black;
            this.GrdCom.Location = new System.Drawing.Point(8, 114);
            this.GrdCom.Name = "GrdCom";
            this.GrdCom.Rows.Count = 1;
            this.GrdCom.Rows.DefaultSize = 19;
            this.GrdCom.Size = new System.Drawing.Size(1005, 363);
            this.GrdCom.StyleInfo = resources.GetString("GrdCom.StyleInfo");
            this.GrdCom.TabIndex = 0;
            // 
            // CmbCom
            // 
            this.CmbCom.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbCom.FormattingEnabled = true;
            this.CmbCom.Items.AddRange(new object[] {
            "Select",
            "Component Vs Supplier",
            "Supplier Vs Component",
            "Component Vs FG Product",
            "Component Pricing History"});
            this.CmbCom.Location = new System.Drawing.Point(97, 19);
            this.CmbCom.Name = "CmbCom";
            this.CmbCom.Size = new System.Drawing.Size(256, 21);
            this.CmbCom.TabIndex = 1;
            this.CmbCom.SelectedIndexChanged += new System.EventHandler(this.CmbCom_SelectedIndexChanged);
            // 
            // lblvend
            // 
            this.lblvend.AutoSize = true;
            this.lblvend.ForeColor = System.Drawing.Color.Black;
            this.lblvend.Location = new System.Drawing.Point(379, 63);
            this.lblvend.Name = "lblvend";
            this.lblvend.Size = new System.Drawing.Size(78, 13);
            this.lblvend.TabIndex = 124127;
            this.lblvend.Text = "Vendor Name :";
            // 
            // BtnExport
            // 
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(874, 19);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(76, 30);
            this.BtnExport.TabIndex = 124131;
            this.BtnExport.Text = "&Export To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // LblF11
            // 
            this.LblF11.AutoSize = true;
            this.LblF11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF11.ForeColor = System.Drawing.Color.Blue;
            this.LblF11.Location = new System.Drawing.Point(708, 65);
            this.LblF11.Name = "LblF11";
            this.LblF11.Size = new System.Drawing.Size(55, 15);
            this.LblF11.TabIndex = 124134;
            this.LblF11.Text = "Press F1";
            this.LblF11.Visible = false;
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrint.BackgroundImage")));
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.White;
            this.BtnPrint.Location = new System.Drawing.Point(874, 51);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(76, 30);
            this.BtnPrint.TabIndex = 124132;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = true;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // CmbExport
            // 
            this.CmbExport.BackColor = System.Drawing.SystemColors.Window;
            this.CmbExport.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbExport.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbExport.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbExport.Items.AddRange(new object[] {
            "Excel"});
            this.CmbExport.Location = new System.Drawing.Point(661, 23);
            this.CmbExport.Margin = new System.Windows.Forms.Padding(4);
            this.CmbExport.Name = "CmbExport";
            this.CmbExport.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbExport.Size = new System.Drawing.Size(92, 23);
            this.CmbExport.TabIndex = 124128;
            this.CmbExport.Tag = "";
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(771, 51);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(76, 30);
            this.BtnRefresh.TabIndex = 124130;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(771, 19);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(76, 30);
            this.BtnProcess.TabIndex = 124129;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // txtVendorName
            // 
            this.txtVendorName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtVendorName.Location = new System.Drawing.Point(458, 61);
            this.txtVendorName.Name = "txtVendorName";
            this.txtVendorName.Size = new System.Drawing.Size(240, 20);
            this.txtVendorName.TabIndex = 124133;
            this.txtVendorName.DoubleClick += new System.EventHandler(this.txtVendorName_DoubleClick);
            this.txtVendorName.Enter += new System.EventHandler(this.txtVendorName_Enter);
            this.txtVendorName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtVendorName_KeyDown);
            this.txtVendorName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtVendorName_KeyPress);
            this.txtVendorName.Leave += new System.EventHandler(this.txtVendorName_Leave);
            // 
            // txtVendorCode
            // 
            this.txtVendorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtVendorCode.Location = new System.Drawing.Point(463, 61);
            this.txtVendorCode.Name = "txtVendorCode";
            this.txtVendorCode.Size = new System.Drawing.Size(194, 20);
            this.txtVendorCode.TabIndex = 124126;
            // 
            // txtItemCode
            // 
            this.txtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtItemCode.Location = new System.Drawing.Point(97, 61);
            this.txtItemCode.Name = "txtItemCode";
            this.txtItemCode.Size = new System.Drawing.Size(221, 20);
            this.txtItemCode.TabIndex = 124135;
            // 
            // TxtItemName
            // 
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Location = new System.Drawing.Point(97, 61);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.Size = new System.Drawing.Size(221, 20);
            this.TxtItemName.TabIndex = 124136;
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            // 
            // panel1
            // 
            this.panel1.Controls.Add(this.GridTrade);
            this.panel1.Controls.Add(this.GrdCom);
            this.panel1.Controls.Add(this.groupBox1);
            this.panel1.Location = new System.Drawing.Point(4, 3);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(1022, 487);
            this.panel1.TabIndex = 124137;
            // 
            // GridTrade
            // 
            this.GridTrade.BackColor = System.Drawing.Color.White;
            this.GridTrade.BackColorAlternate = System.Drawing.Color.White;
            this.GridTrade.BackColorBkg = System.Drawing.Color.Ivory;
            this.GridTrade.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GridTrade.BackColorSel = System.Drawing.Color.Wheat;
            this.GridTrade.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GridTrade.Cols = 6;
            this.GridTrade.ColumnInfo = resources.GetString("GridTrade.ColumnInfo");
            this.GridTrade.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GridTrade.ForeColor = System.Drawing.Color.Black;
            this.GridTrade.ForeColorFixed = System.Drawing.Color.Black;
            this.GridTrade.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GridTrade.GridColor = System.Drawing.Color.Wheat;
            this.GridTrade.GridColorFixed = System.Drawing.Color.Black;
            this.GridTrade.Location = new System.Drawing.Point(8, 114);
            this.GridTrade.Name = "GridTrade";
            this.GridTrade.NodeClosedPicture = null;
            this.GridTrade.NodeOpenPicture = null;
            this.GridTrade.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GridTrade.OutlineCol = -1;
            this.GridTrade.Rows = 1;
            this.GridTrade.Size = new System.Drawing.Size(1005, 363);
            this.GridTrade.StyleInfo = resources.GetString("GridTrade.StyleInfo");
            this.GridTrade.TabIndex = 124138;
            this.GridTrade.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GridTrade.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.LblF12);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.CmbCom);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.CmbExport);
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.LblF11);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.txtItemCode);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.txtVendorName);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.lblvend);
            this.groupBox1.Controls.Add(this.txtVendorCode);
            this.groupBox1.Location = new System.Drawing.Point(8, 6);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1005, 102);
            this.groupBox1.TabIndex = 124137;
            this.groupBox1.TabStop = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.ForeColor = System.Drawing.Color.Black;
            this.label4.Location = new System.Drawing.Point(43, 23);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(40, 13);
            this.label4.TabIndex = 124139;
            this.label4.Text = "Type  :";
            // 
            // LblF12
            // 
            this.LblF12.AutoSize = true;
            this.LblF12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF12.ForeColor = System.Drawing.Color.Blue;
            this.LblF12.Location = new System.Drawing.Point(324, 62);
            this.LblF12.Name = "LblF12";
            this.LblF12.Size = new System.Drawing.Size(55, 15);
            this.LblF12.TabIndex = 124138;
            this.LblF12.Text = "Press F1";
            this.LblF12.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(19, 61);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(64, 13);
            this.label1.TabIndex = 124137;
            this.label1.Text = "Item Name :";
            // 
            // FrmComponentVsSupplier
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1029, 492);
            this.Controls.Add(this.panel1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmComponentVsSupplier";
            this.Text = "Components Vs Supplier";
            this.Load += new System.EventHandler(this.FrmComponentVsSupplier_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdCom)).EndInit();
            this.panel1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GridTrade)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GrdCom;
        private System.Windows.Forms.ComboBox CmbCom;
        private System.Windows.Forms.Label lblvend;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Label LblF11;
        private System.Windows.Forms.Button BtnPrint;
        public System.Windows.Forms.ComboBox CmbExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TextBox txtVendorName;
        private System.Windows.Forms.TextBox txtVendorCode;
        private System.Windows.Forms.TextBox txtItemCode;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label LblF12;
        private System.Windows.Forms.Label label1;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GridTrade;
    }
}