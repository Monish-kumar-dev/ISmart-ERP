namespace SWOT_MFG
{
    partial class FrmTDSPayRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTDSPayRpt));
            this.CmbTDS = new System.Windows.Forms.ComboBox();
            this.LblTDs = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.BTnExport = new System.Windows.Forms.Button();
            this.FlxTDS = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcessData = new System.Windows.Forms.Button();
            this.BtnSummary = new System.Windows.Forms.Button();
            this.RadPartiCular = new System.Windows.Forms.RadioButton();
            this.RadAllDeal = new System.Windows.Forms.RadioButton();
            ((System.ComponentModel.ISupportInitialize)(this.FlxTDS)).BeginInit();
            this.SuspendLayout();
            // 
            // CmbTDS
            // 
            this.CmbTDS.BackColor = System.Drawing.SystemColors.Window;
            this.CmbTDS.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.CmbTDS.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbTDS.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbTDS.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbTDS.Location = new System.Drawing.Point(257, 14);
            this.CmbTDS.Name = "CmbTDS";
            this.CmbTDS.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbTDS.Size = new System.Drawing.Size(212, 23);
            this.CmbTDS.TabIndex = 456;
            this.CmbTDS.Tag = "";
            this.CmbTDS.SelectedIndexChanged += new System.EventHandler(this.CmbTDS_SelectedIndexChanged);
            // 
            // LblTDs
            // 
            this.LblTDs.AutoSize = true;
            this.LblTDs.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTDs.ForeColor = System.Drawing.Color.Black;
            this.LblTDs.Location = new System.Drawing.Point(188, 17);
            this.LblTDs.Name = "LblTDs";
            this.LblTDs.Size = new System.Drawing.Size(66, 15);
            this.LblTDs.TabIndex = 455;
            this.LblTDs.Text = "TDS Type :";
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(758, 15);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(20, 21);
            this.DTP2.TabIndex = 461;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(484, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(42, 15);
            this.label1.TabIndex = 459;
            this.label1.Text = "From :";
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(675, 15);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.ReadOnly = true;
            this.TxtTo.Size = new System.Drawing.Size(103, 21);
            this.TxtTo.TabIndex = 458;
            this.TxtTo.Tag = "S Location";
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(646, 16);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(27, 15);
            this.label2.TabIndex = 460;
            this.label2.Text = "To :";
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(528, 15);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.ReadOnly = true;
            this.TxtFrom.Size = new System.Drawing.Size(103, 21);
            this.TxtFrom.TabIndex = 457;
            this.TxtFrom.Tag = "";
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(611, 15);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(20, 21);
            this.DTP1.TabIndex = 462;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // BTnExport
            // 
            this.BTnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BTnExport.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BTnExport.Location = new System.Drawing.Point(1125, 14);
            this.BTnExport.Name = "BTnExport";
            this.BTnExport.Size = new System.Drawing.Size(108, 27);
            this.BTnExport.TabIndex = 479;
            this.BTnExport.Text = "Export To &Excel";
            this.BTnExport.UseVisualStyleBackColor = true;
            this.BTnExport.Click += new System.EventHandler(this.BTnExport_Click);
            // 
            // FlxTDS
            // 
            this.FlxTDS.AllowEditing = false;
            this.FlxTDS.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictAll;
            this.FlxTDS.BackColor = System.Drawing.Color.White;
            this.FlxTDS.ColumnInfo = resources.GetString("FlxTDS.ColumnInfo");
            this.FlxTDS.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxTDS.Location = new System.Drawing.Point(2, 48);
            this.FlxTDS.Name = "FlxTDS";
            this.FlxTDS.Rows.Count = 4;
            this.FlxTDS.Rows.DefaultSize = 20;
            this.FlxTDS.Rows.Fixed = 4;
            this.FlxTDS.Size = new System.Drawing.Size(1346, 507);
            this.FlxTDS.StyleInfo = resources.GetString("FlxTDS.StyleInfo");
            this.FlxTDS.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxTDS.TabIndex = 481;
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(1238, 14);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(94, 27);
            this.BtnPrint.TabIndex = 483;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRefresh.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnRefresh.Location = new System.Drawing.Point(1013, 14);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(107, 27);
            this.BtnRefresh.TabIndex = 482;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcessData
            // 
            this.BtnProcessData.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcessData.Image = ((System.Drawing.Image)(resources.GetObject("BtnProcessData.Image")));
            this.BtnProcessData.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnProcessData.Location = new System.Drawing.Point(789, 14);
            this.BtnProcessData.Name = "BtnProcessData";
            this.BtnProcessData.Size = new System.Drawing.Size(107, 27);
            this.BtnProcessData.TabIndex = 480;
            this.BtnProcessData.Text = "Pr&ocess";
            this.BtnProcessData.UseVisualStyleBackColor = true;
            this.BtnProcessData.Click += new System.EventHandler(this.BtnProcessData_Click);
            // 
            // BtnSummary
            // 
            this.BtnSummary.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnSummary.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnSummary.Location = new System.Drawing.Point(901, 14);
            this.BtnSummary.Name = "BtnSummary";
            this.BtnSummary.Size = new System.Drawing.Size(107, 27);
            this.BtnSummary.TabIndex = 484;
            this.BtnSummary.Text = "Su&mmary";
            this.BtnSummary.UseVisualStyleBackColor = true;
            this.BtnSummary.Click += new System.EventHandler(this.BtnSummary_Click);
            // 
            // RadPartiCular
            // 
            this.RadPartiCular.AutoSize = true;
            this.RadPartiCular.Location = new System.Drawing.Point(90, 15);
            this.RadPartiCular.Name = "RadPartiCular";
            this.RadPartiCular.Size = new System.Drawing.Size(77, 19);
            this.RadPartiCular.TabIndex = 486;
            this.RadPartiCular.TabStop = true;
            this.RadPartiCular.Text = "Particular";
            this.RadPartiCular.UseVisualStyleBackColor = true;
            this.RadPartiCular.CheckedChanged += new System.EventHandler(this.RadPartiCular_CheckedChanged);
            // 
            // RadAllDeal
            // 
            this.RadAllDeal.AutoSize = true;
            this.RadAllDeal.Location = new System.Drawing.Point(28, 15);
            this.RadAllDeal.Name = "RadAllDeal";
            this.RadAllDeal.Size = new System.Drawing.Size(46, 19);
            this.RadAllDeal.TabIndex = 485;
            this.RadAllDeal.TabStop = true;
            this.RadAllDeal.Text = "ALL";
            this.RadAllDeal.UseVisualStyleBackColor = true;
            this.RadAllDeal.CheckedChanged += new System.EventHandler(this.RadAllDeal_CheckedChanged);
            // 
            // FrmTDSPayRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1348, 552);
            this.Controls.Add(this.RadPartiCular);
            this.Controls.Add(this.RadAllDeal);
            this.Controls.Add(this.BtnSummary);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.BtnRefresh);
            this.Controls.Add(this.FlxTDS);
            this.Controls.Add(this.BtnProcessData);
            this.Controls.Add(this.BTnExport);
            this.Controls.Add(this.DTP1);
            this.Controls.Add(this.CmbTDS);
            this.Controls.Add(this.LblTDs);
            this.Controls.Add(this.DTP2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.TxtFrom);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTDSPayRpt";
            this.Text = "TDS ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmTDSPayRpt_FormClosing);
            this.Load += new System.EventHandler(this.FrmTDSPayRpt_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmTDSPayRpt_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.FlxTDS)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        public System.Windows.Forms.ComboBox CmbTDS;
        private System.Windows.Forms.Label LblTDs;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Button BtnProcessData;
        private System.Windows.Forms.Button BTnExport;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxTDS;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnSummary;
        private System.Windows.Forms.RadioButton RadPartiCular;
        private System.Windows.Forms.RadioButton RadAllDeal;
    }
}