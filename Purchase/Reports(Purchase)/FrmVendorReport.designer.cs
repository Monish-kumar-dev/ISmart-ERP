namespace SWOT_MFG
{
    partial class FrmVendorReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmVendorReport));
            this.panel1 = new System.Windows.Forms.Panel();
            this.GrdVendor = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtPartyName = new System.Windows.Forms.TextBox();
            this.LblPartyCode = new System.Windows.Forms.Label();
            this.TxtPartyCode = new System.Windows.Forms.TextBox();
            this.lbls1 = new System.Windows.Forms.Label();
            this.lblhelp = new System.Windows.Forms.Label();
            this.lbls2 = new System.Windows.Forms.Label();
            this.lbls3 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.Cmbtype = new System.Windows.Forms.ComboBox();
            this.Btnrefresh = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.btnHome = new System.Windows.Forms.Button();
            this.panel1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdVendor)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // panel1
            // 
            this.panel1.Controls.Add(this.GrdVendor);
            this.panel1.Controls.Add(this.groupBox1);
            this.panel1.Location = new System.Drawing.Point(2, 3);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(1022, 506);
            this.panel1.TabIndex = 124138;
            // 
            // GrdVendor
            // 
            this.GrdVendor.BackColor = System.Drawing.Color.White;
            this.GrdVendor.BackColorAlternate = System.Drawing.Color.White;
            this.GrdVendor.BackColorBkg = System.Drawing.Color.White;
            this.GrdVendor.BackColorFixed = System.Drawing.Color.Purple;
            this.GrdVendor.BackColorSel = System.Drawing.Color.White;
            this.GrdVendor.Cols = 22;
            this.GrdVendor.ColumnInfo = resources.GetString("GrdVendor.ColumnInfo");
            this.GrdVendor.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdVendor.ForeColor = System.Drawing.Color.Black;
            this.GrdVendor.ForeColorFixed = System.Drawing.Color.White;
            this.GrdVendor.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdVendor.GridColor = System.Drawing.Color.Wheat;
            this.GrdVendor.GridColorFixed = System.Drawing.Color.Black;
            this.GrdVendor.Location = new System.Drawing.Point(3, 114);
            this.GrdVendor.Name = "GrdVendor";
            this.GrdVendor.NodeClosedPicture = null;
            this.GrdVendor.NodeOpenPicture = null;
            this.GrdVendor.OutlineCol = -1;
            this.GrdVendor.Rows = 2;
            this.GrdVendor.Size = new System.Drawing.Size(1016, 392);
            this.GrdVendor.StyleInfo = resources.GetString("GrdVendor.StyleInfo");
            this.GrdVendor.TabIndex = 124138;
            this.GrdVendor.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TxtPartyName);
            this.groupBox1.Controls.Add(this.LblPartyCode);
            this.groupBox1.Controls.Add(this.TxtPartyCode);
            this.groupBox1.Controls.Add(this.lbls1);
            this.groupBox1.Controls.Add(this.lblhelp);
            this.groupBox1.Controls.Add(this.lbls2);
            this.groupBox1.Controls.Add(this.lbls3);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.Cmbtype);
            this.groupBox1.Controls.Add(this.Btnrefresh);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.btnHome);
            this.groupBox1.Location = new System.Drawing.Point(8, 6);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1010, 102);
            this.groupBox1.TabIndex = 124137;
            this.groupBox1.TabStop = false;
            // 
            // TxtPartyName
            // 
            this.TxtPartyName.AcceptsReturn = true;
            this.TxtPartyName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPartyName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartyName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPartyName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartyName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPartyName.Location = new System.Drawing.Point(222, 51);
            this.TxtPartyName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtPartyName.MaxLength = 200;
            this.TxtPartyName.Name = "TxtPartyName";
            this.TxtPartyName.Size = new System.Drawing.Size(306, 21);
            this.TxtPartyName.TabIndex = 124137;
            this.TxtPartyName.Tag = "S Party Name";
            // 
            // LblPartyCode
            // 
            this.LblPartyCode.AutoSize = true;
            this.LblPartyCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblPartyCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblPartyCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPartyCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblPartyCode.Location = new System.Drawing.Point(41, 53);
            this.LblPartyCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblPartyCode.Name = "LblPartyCode";
            this.LblPartyCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblPartyCode.Size = new System.Drawing.Size(72, 15);
            this.LblPartyCode.TabIndex = 124138;
            this.LblPartyCode.Text = "Party Code :";
            // 
            // TxtPartyCode
            // 
            this.TxtPartyCode.AcceptsReturn = true;
            this.TxtPartyCode.BackColor = System.Drawing.Color.White;
            this.TxtPartyCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartyCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPartyCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartyCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPartyCode.Location = new System.Drawing.Point(113, 51);
            this.TxtPartyCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtPartyCode.MaxLength = 100;
            this.TxtPartyCode.Name = "TxtPartyCode";
            this.TxtPartyCode.ReadOnly = true;
            this.TxtPartyCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPartyCode.Size = new System.Drawing.Size(110, 21);
            this.TxtPartyCode.TabIndex = 124136;
            this.TxtPartyCode.Tag = "S Party Code";
            this.TxtPartyCode.DoubleClick += new System.EventHandler(this.TxtPartyCode_DoubleClick);
            this.TxtPartyCode.Enter += new System.EventHandler(this.TxtPartyCode_Enter);
            this.TxtPartyCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartyCode_KeyDown);
            this.TxtPartyCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartyCode_KeyPress);
            this.TxtPartyCode.Leave += new System.EventHandler(this.TxtPartyCode_Leave);
            // 
            // lbls1
            // 
            this.lbls1.AutoSize = true;
            this.lbls1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls1.ForeColor = System.Drawing.Color.Blue;
            this.lbls1.Location = new System.Drawing.Point(157, 54);
            this.lbls1.Name = "lbls1";
            this.lbls1.Size = new System.Drawing.Size(13, 16);
            this.lbls1.TabIndex = 124139;
            this.lbls1.Text = "*";
            // 
            // lblhelp
            // 
            this.lblhelp.AutoSize = true;
            this.lblhelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp.Location = new System.Drawing.Point(551, 55);
            this.lblhelp.Name = "lblhelp";
            this.lblhelp.Size = new System.Drawing.Size(58, 15);
            this.lblhelp.TabIndex = 124140;
            this.lblhelp.Text = "Press F1 \r\n";
            this.lblhelp.Visible = false;
            // 
            // lbls2
            // 
            this.lbls2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls2.ForeColor = System.Drawing.Color.Blue;
            this.lbls2.Location = new System.Drawing.Point(535, 57);
            this.lbls2.Name = "lbls2";
            this.lbls2.Size = new System.Drawing.Size(10, 11);
            this.lbls2.TabIndex = 124141;
            this.lbls2.Text = "*";
            // 
            // lbls3
            // 
            this.lbls3.AutoSize = true;
            this.lbls3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls3.ForeColor = System.Drawing.Color.Blue;
            this.lbls3.Location = new System.Drawing.Point(375, 25);
            this.lbls3.Name = "lbls3";
            this.lbls3.Size = new System.Drawing.Size(12, 15);
            this.lbls3.TabIndex = 124135;
            this.lbls3.Text = "*";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label4.Location = new System.Drawing.Point(74, 25);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(39, 15);
            this.label4.TabIndex = 124134;
            this.label4.Text = "Type :";
            // 
            // Cmbtype
            // 
            this.Cmbtype.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.Cmbtype.FormattingEnabled = true;
            this.Cmbtype.Items.AddRange(new object[] {
            "Supplier",
            "SubContractor",
            "Service Provider",
            "Both",
            "All"});
            this.Cmbtype.Location = new System.Drawing.Point(114, 23);
            this.Cmbtype.Name = "Cmbtype";
            this.Cmbtype.Size = new System.Drawing.Size(250, 21);
            this.Cmbtype.TabIndex = 124133;
            // 
            // Btnrefresh
            // 
            this.Btnrefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnrefresh.BackgroundImage")));
            this.Btnrefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnrefresh.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnrefresh.ForeColor = System.Drawing.Color.White;
            this.Btnrefresh.Location = new System.Drawing.Point(726, 42);
            this.Btnrefresh.Name = "Btnrefresh";
            this.Btnrefresh.Size = new System.Drawing.Size(76, 30);
            this.Btnrefresh.TabIndex = 124130;
            this.Btnrefresh.Text = "&Refresh";
            this.Btnrefresh.UseVisualStyleBackColor = true;
            this.Btnrefresh.Click += new System.EventHandler(this.Btnrefresh_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(808, 42);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(76, 30);
            this.BtnExport.TabIndex = 124131;
            this.BtnExport.Text = "&Export To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // btnHome
            // 
            this.btnHome.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnHome.BackgroundImage")));
            this.btnHome.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnHome.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnHome.ForeColor = System.Drawing.Color.White;
            this.btnHome.Location = new System.Drawing.Point(644, 42);
            this.btnHome.Name = "btnHome";
            this.btnHome.Size = new System.Drawing.Size(76, 30);
            this.btnHome.TabIndex = 124129;
            this.btnHome.Text = "&Process";
            this.btnHome.UseVisualStyleBackColor = true;
            this.btnHome.Click += new System.EventHandler(this.btnHome_Click);
            // 
            // FrmVendorReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1026, 513);
            this.Controls.Add(this.panel1);
            this.Name = "FrmVendorReport";
            this.Text = "VendorDetails";
            this.Load += new System.EventHandler(this.FrmVendorReport_Load);
            this.panel1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdVendor)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Panel panel1;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdVendor;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtPartyName;
        public System.Windows.Forms.Label LblPartyCode;
        public System.Windows.Forms.TextBox TxtPartyCode;
        private System.Windows.Forms.Label lbls1;
        private System.Windows.Forms.Label lblhelp;
        private System.Windows.Forms.Label lbls2;
        private System.Windows.Forms.Label lbls3;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox Cmbtype;
        private System.Windows.Forms.Button Btnrefresh;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button btnHome;


    }
}