namespace SWOT_MFG
{
    partial class FrmFinalProductReqestionReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmFinalProductReqestionReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.TxtRequestNo = new System.Windows.Forms.TextBox();
            this.LblRequestNo = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLocation = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.ProdWIP = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.ProdWIP)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.TxtRequestNo);
            this.groupBox1.Controls.Add(this.LblRequestNo);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Controls.Add(this.LblLocation);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(853, 93);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // TxtItemName
            // 
            this.TxtItemName.Location = new System.Drawing.Point(190, 66);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(199, 20);
            this.TxtItemName.TabIndex = 6816;
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.Location = new System.Drawing.Point(92, 66);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.Size = new System.Drawing.Size(99, 20);
            this.TxtItemCode.TabIndex = 6815;
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(25, 69);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(61, 13);
            this.label3.TabIndex = 6814;
            this.label3.Text = "Item Code: ";
            // 
            // DTP2
            // 
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP2.Location = new System.Drawing.Point(465, 36);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(79, 20);
            this.DTP2.TabIndex = 6813;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(416, 42);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(52, 13);
            this.label2.TabIndex = 6812;
            this.label2.Text = "To Date: ";
            // 
            // DTP1
            // 
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP1.Location = new System.Drawing.Point(465, 13);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(79, 20);
            this.DTP1.TabIndex = 6811;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(406, 17);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(62, 13);
            this.label1.TabIndex = 6810;
            this.label1.Text = "From Date: ";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(565, 11);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(89, 30);
            this.BtnProcess.TabIndex = 6809;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(761, 11);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(85, 30);
            this.BtnExport.TabIndex = 6808;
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
            this.BtnRefresh.Location = new System.Drawing.Point(664, 11);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(88, 30);
            this.BtnRefresh.TabIndex = 6807;
            this.BtnRefresh.Text = "Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // TxtRequestNo
            // 
            this.TxtRequestNo.Location = new System.Drawing.Point(94, 39);
            this.TxtRequestNo.Name = "TxtRequestNo";
            this.TxtRequestNo.Size = new System.Drawing.Size(201, 20);
            this.TxtRequestNo.TabIndex = 7;
            this.TxtRequestNo.DoubleClick += new System.EventHandler(this.TxtRequestNo_DoubleClick);
            this.TxtRequestNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtRequestNo_KeyDown);
            this.TxtRequestNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtRequestNo_KeyPress);
            // 
            // LblRequestNo
            // 
            this.LblRequestNo.AutoSize = true;
            this.LblRequestNo.Location = new System.Drawing.Point(18, 42);
            this.LblRequestNo.Name = "LblRequestNo";
            this.LblRequestNo.Size = new System.Drawing.Size(70, 13);
            this.LblRequestNo.TabIndex = 6;
            this.LblRequestNo.Text = "Request No: ";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.Location = new System.Drawing.Point(192, 13);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(199, 20);
            this.TxtLocationName.TabIndex = 5;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.Location = new System.Drawing.Point(94, 13);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(99, 20);
            this.TxtLocationCode.TabIndex = 4;
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // LblLocation
            // 
            this.LblLocation.AutoSize = true;
            this.LblLocation.Location = new System.Drawing.Point(6, 16);
            this.LblLocation.Name = "LblLocation";
            this.LblLocation.Size = new System.Drawing.Size(82, 13);
            this.LblLocation.TabIndex = 3;
            this.LblLocation.Text = "Location Code: ";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.ProdWIP);
            this.groupBox2.Location = new System.Drawing.Point(0, 91);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(846, 405);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // ProdWIP
            // 
            this.ProdWIP.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.ProdWIP.BackColor = System.Drawing.Color.White;
            this.ProdWIP.BackColorAlternate = System.Drawing.Color.Transparent;
            this.ProdWIP.BackColorFixed = System.Drawing.Color.LightBlue;
            this.ProdWIP.BackColorSel = System.Drawing.Color.OliveDrab;
            this.ProdWIP.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.ProdWIP.Cols = 14;
            this.ProdWIP.ColumnInfo = resources.GetString("ProdWIP.ColumnInfo");
            this.ProdWIP.FixedCols = 0;
            this.ProdWIP.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ProdWIP.ForeColor = System.Drawing.Color.Black;
            this.ProdWIP.ForeColorFixed = System.Drawing.Color.Black;
            this.ProdWIP.ForeColorSel = System.Drawing.Color.White;
            this.ProdWIP.GridColor = System.Drawing.Color.Silver;
            this.ProdWIP.GridColorFixed = System.Drawing.Color.Black;
            this.ProdWIP.Location = new System.Drawing.Point(0, 8);
            this.ProdWIP.Name = "ProdWIP";
            this.ProdWIP.NodeClosedPicture = null;
            this.ProdWIP.NodeOpenPicture = null;
            this.ProdWIP.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.ProdWIP.OutlineCol = 0;
            this.ProdWIP.Rows = 2;
            this.ProdWIP.ShowThemedHeaders = C1.Win.C1FlexGrid.ShowThemedHeadersEnum.SelectedOnly;
            this.ProdWIP.Size = new System.Drawing.Size(846, 391);
            this.ProdWIP.StyleInfo = resources.GetString("ProdWIP.StyleInfo");
            this.ProdWIP.TabIndex = 5;
            this.ProdWIP.Tree.Column = 0;
            this.ProdWIP.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.ProdWIP.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmFinalProductReqestionReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(853, 497);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmFinalProductReqestionReport";
            this.Tag = "Final Product Requestion Report";
            this.Text = "Final Product Request";
            this.Load += new System.EventHandler(this.FrmFinalProductReqestionReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.ProdWIP)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblLocation;
        private System.Windows.Forms.TextBox TxtRequestNo;
        private System.Windows.Forms.Label LblRequestNo;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic ProdWIP;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.Label label3;
    }
}