namespace SWOT_MFG
{
    partial class FrmRoll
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmRoll));
            this.label1 = new System.Windows.Forms.Label();
            this.DTP = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.txtIncentivename = new System.Windows.Forms.TextBox();
            this.lblhelp = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.comboBox1 = new System.Windows.Forms.ComboBox();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.Btnrefresh = new System.Windows.Forms.Button();
            this.flxIncentive11 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.flxIncentive = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.flxIncentive11)).BeginInit();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.flxIncentive)).BeginInit();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(45, 30);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(36, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "Date :";
            this.label1.Visible = false;
            // 
            // DTP
            // 
            this.DTP.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP.Location = new System.Drawing.Point(87, 28);
            this.DTP.Name = "DTP";
            this.DTP.Size = new System.Drawing.Size(103, 20);
            this.DTP.TabIndex = 1;
            this.DTP.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(233, 31);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(68, 13);
            this.label2.TabIndex = 2;
            this.label2.Text = "Department :";
            // 
            // txtIncentivename
            // 
            this.txtIncentivename.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtIncentivename.Location = new System.Drawing.Point(306, 28);
            this.txtIncentivename.Name = "txtIncentivename";
            this.txtIncentivename.Size = new System.Drawing.Size(225, 20);
            this.txtIncentivename.TabIndex = 3;
            this.txtIncentivename.Visible = false;
            this.txtIncentivename.LocationChanged += new System.EventHandler(this.txtIncentivename_LocationChanged);
            this.txtIncentivename.DoubleClick += new System.EventHandler(this.txtIncentivename_DoubleClick);
            this.txtIncentivename.Enter += new System.EventHandler(this.txtIncentivename_Enter);
            this.txtIncentivename.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtIncentivename_KeyDown);
            this.txtIncentivename.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtIncentivename_KeyPress);
            this.txtIncentivename.Leave += new System.EventHandler(this.txtIncentivename_Leave);
            // 
            // lblhelp
            // 
            this.lblhelp.AutoSize = true;
            this.lblhelp.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp.Location = new System.Drawing.Point(536, 32);
            this.lblhelp.Name = "lblhelp";
            this.lblhelp.Size = new System.Drawing.Size(48, 13);
            this.lblhelp.TabIndex = 4;
            this.lblhelp.Text = "Press F1";
            this.lblhelp.Visible = false;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.comboBox1);
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.Btnrefresh);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1150, 66);
            this.groupBox1.TabIndex = 5;
            this.groupBox1.TabStop = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(970, 46);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(22, 13);
            this.label5.TabIndex = 6700;
            this.label5.Text = "0 --";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(970, 19);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(22, 13);
            this.label6.TabIndex = 6699;
            this.label6.Text = "1 --";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.ForeColor = System.Drawing.Color.Red;
            this.label4.Location = new System.Drawing.Point(993, 46);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(67, 13);
            this.label4.TabIndex = 6698;
            this.label4.Text = "Not Approve";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.ForeColor = System.Drawing.Color.DarkGreen;
            this.label3.Location = new System.Drawing.Point(993, 19);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(53, 13);
            this.label3.TabIndex = 8;
            this.label3.Text = "Approved";
            // 
            // comboBox1
            // 
            this.comboBox1.BackColor = System.Drawing.Color.LightGray;
            this.comboBox1.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.comboBox1.FormattingEnabled = true;
            this.comboBox1.Location = new System.Drawing.Point(306, 28);
            this.comboBox1.Name = "comboBox1";
            this.comboBox1.Size = new System.Drawing.Size(179, 21);
            this.comboBox1.TabIndex = 6697;
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(782, 29);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 25);
            this.BtnExcelExport.TabIndex = 6696;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Location = new System.Drawing.Point(612, 28);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(82, 25);
            this.BtnProcess.TabIndex = 6693;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(820, 28);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(80, 25);
            this.BtnPrint.TabIndex = 6695;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // Btnrefresh
            // 
            this.Btnrefresh.BackColor = System.Drawing.SystemColors.Control;
            this.Btnrefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnrefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.Btnrefresh.ForeColor = System.Drawing.Color.Black;
            this.Btnrefresh.Location = new System.Drawing.Point(700, 28);
            this.Btnrefresh.Name = "Btnrefresh";
            this.Btnrefresh.Size = new System.Drawing.Size(76, 25);
            this.Btnrefresh.TabIndex = 6694;
            this.Btnrefresh.Text = "&Refresh";
            this.Btnrefresh.UseVisualStyleBackColor = false;
            this.Btnrefresh.Click += new System.EventHandler(this.Btnrefresh_Click);
            // 
            // flxIncentive11
            // 
            this.flxIncentive11.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.flxIncentive11.ColumnInfo = "12,4,0,0,0,95,Columns:";
            this.flxIncentive11.Dock = System.Windows.Forms.DockStyle.Fill;
            this.flxIncentive11.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.flxIncentive11.Location = new System.Drawing.Point(3, 16);
            this.flxIncentive11.Name = "flxIncentive11";
            this.flxIncentive11.Rows.Count = 1;
            this.flxIncentive11.Rows.DefaultSize = 19;
            this.flxIncentive11.Size = new System.Drawing.Size(1144, 444);
            this.flxIncentive11.StyleInfo = resources.GetString("flxIncentive11.StyleInfo");
            this.flxIncentive11.TabIndex = 6;
            this.flxIncentive11.Tree.Column = 0;
            this.flxIncentive11.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.Leaf;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.flxIncentive);
            this.groupBox2.Controls.Add(this.flxIncentive11);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 66);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1150, 463);
            this.groupBox2.TabIndex = 7;
            this.groupBox2.TabStop = false;
            // 
            // flxIncentive
            // 
            this.flxIncentive.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.flxIncentive.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.flxIncentive.ColumnInfo = "12,6,0,0,0,100,Columns:0{AllowMerging:True;}\t1{AllowMerging:True;}\t";
            this.flxIncentive.Dock = System.Windows.Forms.DockStyle.Fill;
            this.flxIncentive.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.flxIncentive.Location = new System.Drawing.Point(3, 16);
            this.flxIncentive.Name = "flxIncentive";
            this.flxIncentive.Rows.Count = 1;
            this.flxIncentive.Rows.DefaultSize = 20;
            this.flxIncentive.Size = new System.Drawing.Size(1144, 444);
            this.flxIncentive.StyleInfo = resources.GetString("flxIncentive.StyleInfo");
            this.flxIncentive.TabIndex = 14;
            this.flxIncentive.Tree.Column = 0;
            // 
            // FrmRoll
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1150, 529);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.lblhelp);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.DTP);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.txtIncentivename);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmRoll";
            this.Tag = "rolereport";
            this.Text = "Roll Master ";
            this.Load += new System.EventHandler(this.FrmIncentiveReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.flxIncentive11)).EndInit();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.flxIncentive)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker DTP;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox txtIncentivename;
        private System.Windows.Forms.Label lblhelp;
        private System.Windows.Forms.GroupBox groupBox1;
        private C1.Win.C1FlexGrid.C1FlexGrid flxIncentive11;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button Btnrefresh;
        private System.Windows.Forms.ComboBox comboBox1;
        private C1.Win.C1FlexGrid.C1FlexGrid flxIncentive;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label4;
    }
}