namespace SWOT_MFG
{
    partial class FrmFGListRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmFGListRpt));
            this.FlexFGList = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.LblHp4 = new System.Windows.Forms.Label();
            this.LblLocCode = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.LblHlp = new System.Windows.Forms.Label();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnExpToPDF = new System.Windows.Forms.Button();
            this._btnPrint = new System.Windows.Forms.Button();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.FlexFGList)).BeginInit();
            this.SuspendLayout();
            // 
            // FlexFGList
            // 
            this.FlexFGList.AllowAddNew = true;
            this.FlexFGList.ColumnInfo = resources.GetString("FlexFGList.ColumnInfo");
            this.FlexFGList.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexFGList.Location = new System.Drawing.Point(8, 67);
            this.FlexFGList.Name = "FlexFGList";
            this.FlexFGList.Rows.Count = 2;
            this.FlexFGList.Rows.DefaultSize = 20;
            this.FlexFGList.Size = new System.Drawing.Size(1198, 450);
            this.FlexFGList.StyleInfo = resources.GetString("FlexFGList.StyleInfo");
            this.FlexFGList.TabIndex = 211;
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(506, 13);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(333, 21);
            this.TxtItemName.TabIndex = 212;
            this.TxtItemName.Tag = "S Item Code";
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            // 
            // LblHp4
            // 
            this.LblHp4.AutoSize = true;
            this.LblHp4.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp4.ForeColor = System.Drawing.Color.Blue;
            this.LblHp4.Location = new System.Drawing.Point(313, 15);
            this.LblHp4.Name = "LblHp4";
            this.LblHp4.Size = new System.Drawing.Size(105, 15);
            this.LblHp4.TabIndex = 216;
            this.LblHp4.Text = "Press F1 For Help";
            this.LblHp4.Visible = false;
            // 
            // LblLocCode
            // 
            this.LblLocCode.AutoSize = true;
            this.LblLocCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblLocCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocCode.ForeColor = System.Drawing.Color.Black;
            this.LblLocCode.Location = new System.Drawing.Point(20, 15);
            this.LblLocCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocCode.Name = "LblLocCode";
            this.LblLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocCode.Size = new System.Drawing.Size(92, 15);
            this.LblLocCode.TabIndex = 215;
            this.LblLocCode.Text = "Location Code :";
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.Color.White;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocCode.Location = new System.Drawing.Point(122, 13);
            this.TxtLocCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocCode.MaxLength = 100;
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.ReadOnly = true;
            this.TxtLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocCode.Size = new System.Drawing.Size(159, 21);
            this.TxtLocCode.TabIndex = 214;
            this.TxtLocCode.TabStop = false;
            this.TxtLocCode.Tag = "S Location Code";
            this.TxtLocCode.Visible = false;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(428, 14);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(74, 15);
            this.label6.TabIndex = 213;
            this.label6.Text = "Item Name :";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(657, 13);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(159, 21);
            this.TxtItemCode.TabIndex = 217;
            this.TxtItemCode.Tag = "S Item Code";
            this.TxtItemCode.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationName.Location = new System.Drawing.Point(111, 13);
            this.TxtLocationName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocationName.MaxLength = 100;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationName.Size = new System.Drawing.Size(200, 21);
            this.TxtLocationName.TabIndex = 220;
            this.TxtLocationName.TabStop = false;
            this.TxtLocationName.Tag = "S Location Code";
            this.TxtLocationName.TextChanged += new System.EventHandler(this.TxtLocCode_TextChanged);
            this.TxtLocationName.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocationName.Enter += new System.EventHandler(this.TxtLocCode_Enter);
            this.TxtLocationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            this.TxtLocationName.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            // 
            // LblHlp
            // 
            this.LblHlp.AutoSize = true;
            this.LblHlp.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHlp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblHlp.Location = new System.Drawing.Point(847, 15);
            this.LblHlp.Name = "LblHlp";
            this.LblHlp.Size = new System.Drawing.Size(105, 15);
            this.LblHlp.TabIndex = 221;
            this.LblHlp.Text = "Press F1 For Help";
            this.LblHlp.Visible = false;
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Location = new System.Drawing.Point(1027, 35);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(100, 25);
            this.BtnExcelExport.TabIndex = 226;
            this.BtnExcelExport.Text = "Export to &Excel";
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnExpToPDF
            // 
            this.BtnExpToPDF.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExpToPDF.Location = new System.Drawing.Point(925, 35);
            this.BtnExpToPDF.Name = "BtnExpToPDF";
            this.BtnExpToPDF.Size = new System.Drawing.Size(100, 25);
            this.BtnExpToPDF.TabIndex = 225;
            this.BtnExpToPDF.Text = "Export to Pd&f";
            this.BtnExpToPDF.Visible = false;
            this.BtnExpToPDF.Click += new System.EventHandler(this.BtnExpToPDF_Click);
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Location = new System.Drawing.Point(1129, 35);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(80, 25);
            this._btnPrint.TabIndex = 224;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(1129, 5);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(80, 25);
            this.btnRefresh.TabIndex = 222;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.BtnRef_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(1027, 5);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 25);
            this.BtnProcess.TabIndex = 223;
            this.BtnProcess.Text = "Pr&ocess";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // FrmFGListRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1213, 522);
            this.Controls.Add(this.BtnExcelExport);
            this.Controls.Add(this.BtnExpToPDF);
            this.Controls.Add(this._btnPrint);
            this.Controls.Add(this.btnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.LblHlp);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtItemName);
            this.Controls.Add(this.LblHp4);
            this.Controls.Add(this.LblLocCode);
            this.Controls.Add(this.TxtLocCode);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.FlexFGList);
            this.Controls.Add(this.TxtItemCode);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmFGListRpt";
            this.Text = "FG List";
            this.Activated += new System.EventHandler(this.FrmFGListRpt_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmFGListRpt_FormClosing);
            this.Load += new System.EventHandler(this.FrmFGListRpt_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlexFGList)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid FlexFGList;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Label LblHp4;
        public System.Windows.Forms.Label LblLocCode;
        public System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtItemCode;
        public System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label LblHlp;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnExpToPDF;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
    }
}