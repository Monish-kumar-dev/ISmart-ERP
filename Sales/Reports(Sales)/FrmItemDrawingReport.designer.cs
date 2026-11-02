namespace SWOT_MFG
{
    partial class FrmItemDrawingReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmItemDrawingReport));
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.txtItemCode = new System.Windows.Forms.TextBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.panel1 = new System.Windows.Forms.Panel();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.button1 = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.LblF12 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.GrdCom = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.innpanel = new System.Windows.Forms.Panel();
            this.btn2cancel = new System.Windows.Forms.Button();
            this.btnok = new System.Windows.Forms.Button();
            this.FlexDwgExcel = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.lblInnPartName = new System.Windows.Forms.Label();
            this.txtInnPartName = new System.Windows.Forms.TextBox();
            this.txtInnPartId = new System.Windows.Forms.TextBox();
            this.lblinnpartid = new System.Windows.Forms.Label();
            this.panel1.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCom)).BeginInit();
            this.innpanel.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexDwgExcel)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnExport
            // 
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(756, 19);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(76, 30);
            this.BtnExport.TabIndex = 124131;
            this.BtnExport.Text = "&Export To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrint.BackgroundImage")));
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.White;
            this.BtnPrint.Location = new System.Drawing.Point(500, 19);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(76, 30);
            this.BtnPrint.TabIndex = 124132;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = true;
            this.BtnPrint.Visible = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(674, 19);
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
            this.BtnProcess.Location = new System.Drawing.Point(592, 19);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(76, 30);
            this.BtnProcess.TabIndex = 124129;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // txtItemCode
            // 
            this.txtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtItemCode.Location = new System.Drawing.Point(93, 45);
            this.txtItemCode.Name = "txtItemCode";
            this.txtItemCode.Size = new System.Drawing.Size(221, 20);
            this.txtItemCode.TabIndex = 124135;
            // 
            // TxtItemName
            // 
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Location = new System.Drawing.Point(93, 45);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.Size = new System.Drawing.Size(244, 20);
            this.TxtItemName.TabIndex = 124136;
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            // 
            // panel1
            // 
            this.panel1.Controls.Add(this.groupBox1);
            this.panel1.Controls.Add(this.GrdCom);
            this.panel1.Controls.Add(this.innpanel);
            this.panel1.Location = new System.Drawing.Point(4, 3);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(1022, 460);
            this.panel1.TabIndex = 124137;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.button1);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.LblF12);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.txtItemCode);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Location = new System.Drawing.Point(8, 6);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1005, 75);
            this.groupBox1.TabIndex = 124137;
            this.groupBox1.TabStop = false;
            // 
            // button1
            // 
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(902, 14);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(76, 30);
            this.button1.TabIndex = 124142;
            this.button1.Text = "&Click";
            this.button1.UseVisualStyleBackColor = true;
            this.button1.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(343, 21);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(55, 15);
            this.label3.TabIndex = 124141;
            this.label3.Text = "Press F1";
            this.label3.Visible = false;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Location = new System.Drawing.Point(93, 19);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.Size = new System.Drawing.Size(244, 20);
            this.TxtEntryNo.TabIndex = 124140;
            this.TxtEntryNo.DoubleClick += new System.EventHandler(this.TxtEntryNo_DoubleClick);
            this.TxtEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEntryNo_KeyDown);
            this.TxtEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEntryNo_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(30, 21);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(59, 15);
            this.label2.TabIndex = 124139;
            this.label2.Text = "Entry No :";
            // 
            // LblF12
            // 
            this.LblF12.AutoSize = true;
            this.LblF12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF12.ForeColor = System.Drawing.Color.Blue;
            this.LblF12.Location = new System.Drawing.Point(343, 48);
            this.LblF12.Name = "LblF12";
            this.LblF12.Size = new System.Drawing.Size(55, 15);
            this.LblF12.TabIndex = 124138;
            this.LblF12.Text = "Press F1";
            this.LblF12.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(15, 47);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(74, 15);
            this.label1.TabIndex = 124137;
            this.label1.Text = "Item Name :";
            // 
            // GrdCom
            // 
            this.GrdCom.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdCom.AllowEditing = false;
            this.GrdCom.ColumnInfo = resources.GetString("GrdCom.ColumnInfo");
            this.GrdCom.Location = new System.Drawing.Point(9, 95);
            this.GrdCom.Name = "GrdCom";
            this.GrdCom.Rows.DefaultSize = 19;
            this.GrdCom.Size = new System.Drawing.Size(1004, 356);
            this.GrdCom.TabIndex = 124140;
            this.GrdCom.SetupEditor += new C1.Win.C1FlexGrid.RowColEventHandler(this.GrdCom_SetupEditor);
            this.GrdCom.Click += new System.EventHandler(this.GrdCom_Click);
            this.GrdCom.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdCom_KeyDown);
            // 
            // innpanel
            // 
            this.innpanel.Controls.Add(this.btn2cancel);
            this.innpanel.Controls.Add(this.btnok);
            this.innpanel.Controls.Add(this.FlexDwgExcel);
            this.innpanel.Controls.Add(this.lblInnPartName);
            this.innpanel.Controls.Add(this.txtInnPartName);
            this.innpanel.Controls.Add(this.txtInnPartId);
            this.innpanel.Controls.Add(this.lblinnpartid);
            this.innpanel.Location = new System.Drawing.Point(41, 111);
            this.innpanel.Name = "innpanel";
            this.innpanel.Size = new System.Drawing.Size(948, 336);
            this.innpanel.TabIndex = 124139;
            // 
            // btn2cancel
            // 
            this.btn2cancel.BackColor = System.Drawing.Color.White;
            this.btn2cancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btn2cancel.BackgroundImage")));
            this.btn2cancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btn2cancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btn2cancel.ForeColor = System.Drawing.Color.White;
            this.btn2cancel.Location = new System.Drawing.Point(470, 288);
            this.btn2cancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.btn2cancel.Name = "btn2cancel";
            this.btn2cancel.Size = new System.Drawing.Size(77, 30);
            this.btn2cancel.TabIndex = 6751;
            this.btn2cancel.Text = "&Cancel";
            this.btn2cancel.UseVisualStyleBackColor = false;
            this.btn2cancel.Click += new System.EventHandler(this.btn2cancel_Click);
            // 
            // btnok
            // 
            this.btnok.BackColor = System.Drawing.Color.White;
            this.btnok.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnok.BackgroundImage")));
            this.btnok.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnok.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnok.ForeColor = System.Drawing.Color.White;
            this.btnok.Location = new System.Drawing.Point(386, 288);
            this.btnok.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.btnok.Name = "btnok";
            this.btnok.Size = new System.Drawing.Size(76, 30);
            this.btnok.TabIndex = 6750;
            this.btnok.Text = "&Ok";
            this.btnok.UseVisualStyleBackColor = false;
            this.btnok.Click += new System.EventHandler(this.btnok_Click);
            // 
            // FlexDwgExcel
            // 
            this.FlexDwgExcel.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlexDwgExcel.BackColor = System.Drawing.Color.LightGray;
            this.FlexDwgExcel.ColumnInfo = resources.GetString("FlexDwgExcel.ColumnInfo");
            this.FlexDwgExcel.Font = new System.Drawing.Font("Calibri", 9F);
            this.FlexDwgExcel.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexDwgExcel.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexDwgExcel.Location = new System.Drawing.Point(13, 44);
            this.FlexDwgExcel.Name = "FlexDwgExcel";
            this.FlexDwgExcel.Rows.Count = 2;
            this.FlexDwgExcel.Rows.DefaultSize = 21;
            this.FlexDwgExcel.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlexDwgExcel.ShowCursor = true;
            this.FlexDwgExcel.Size = new System.Drawing.Size(932, 238);
            this.FlexDwgExcel.StyleInfo = resources.GetString("FlexDwgExcel.StyleInfo");
            this.FlexDwgExcel.TabIndex = 6745;
            this.FlexDwgExcel.Tag = "";
            this.FlexDwgExcel.Click += new System.EventHandler(this.FlexDwgExcel_Click);
            // 
            // lblInnPartName
            // 
            this.lblInnPartName.AutoSize = true;
            this.lblInnPartName.Location = new System.Drawing.Point(467, 18);
            this.lblInnPartName.Name = "lblInnPartName";
            this.lblInnPartName.Size = new System.Drawing.Size(59, 13);
            this.lblInnPartName.TabIndex = 6749;
            this.lblInnPartName.Text = "Mat Code :";
            // 
            // txtInnPartName
            // 
            this.txtInnPartName.Location = new System.Drawing.Point(536, 15);
            this.txtInnPartName.Name = "txtInnPartName";
            this.txtInnPartName.Size = new System.Drawing.Size(266, 20);
            this.txtInnPartName.TabIndex = 6748;
            // 
            // txtInnPartId
            // 
            this.txtInnPartId.Location = new System.Drawing.Point(160, 18);
            this.txtInnPartId.Name = "txtInnPartId";
            this.txtInnPartId.Size = new System.Drawing.Size(240, 20);
            this.txtInnPartId.TabIndex = 6747;
            // 
            // lblinnpartid
            // 
            this.lblinnpartid.AutoSize = true;
            this.lblinnpartid.Location = new System.Drawing.Point(106, 21);
            this.lblinnpartid.Name = "lblinnpartid";
            this.lblinnpartid.Size = new System.Drawing.Size(44, 13);
            this.lblinnpartid.TabIndex = 6746;
            this.lblinnpartid.Text = "Part Id :";
            // 
            // FrmItemDrawingReport
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1029, 471);
            this.Controls.Add(this.panel1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmItemDrawingReport";
            this.Tag = "Item Drawing Report";
            this.Text = "Item Drawing";
            this.Load += new System.EventHandler(this.FrmComponentVsSupplier_Load);
            this.panel1.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCom)).EndInit();
            this.innpanel.ResumeLayout(false);
            this.innpanel.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexDwgExcel)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TextBox txtItemCode;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label LblF12;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Panel innpanel;
        private System.Windows.Forms.Button btn2cancel;
        private System.Windows.Forms.Button btnok;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexDwgExcel;
        private System.Windows.Forms.Label lblInnPartName;
        private System.Windows.Forms.TextBox txtInnPartName;
        private System.Windows.Forms.TextBox txtInnPartId;
        private System.Windows.Forms.Label lblinnpartid;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdCom;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button button1;
    }
}