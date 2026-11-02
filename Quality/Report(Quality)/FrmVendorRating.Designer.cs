namespace SWOT_MFG
{
    partial class FrmVendorRating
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmVendorRating));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocation = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.button2 = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TxtCmbMonth = new System.Windows.Forms.ComboBox();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.TxtVenName = new System.Windows.Forms.TextBox();
            this.TxtVenCo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GrdVendorRating = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.label11 = new System.Windows.Forms.Label();
            this.label13 = new System.Windows.Forms.Label();
            this.label10 = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.lblMainTitle = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.CmbVendorType = new System.Windows.Forms.ComboBox();
            this.label6 = new System.Windows.Forms.Label();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdVendorRating)).BeginInit();
            this.groupBox3.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.CmbVendorType);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.TxtLocation);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.button2);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.TxtCmbMonth);
            this.groupBox1.Controls.Add(this.TxtYear);
            this.groupBox1.Controls.Add(this.TxtVenName);
            this.groupBox1.Controls.Add(this.TxtVenCo);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1146, 104);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.Gainsboro;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Location = new System.Drawing.Point(175, 25);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(218, 20);
            this.TxtLocationName.TabIndex = 13;
            // 
            // TxtLocation
            // 
            this.TxtLocation.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocation.Location = new System.Drawing.Point(99, 25);
            this.TxtLocation.Name = "TxtLocation";
            this.TxtLocation.Size = new System.Drawing.Size(80, 20);
            this.TxtLocation.TabIndex = 12;
            this.TxtLocation.DoubleClick += new System.EventHandler(this.TxtLocation_DoubleClick);
            this.TxtLocation.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocation_KeyDown);
            this.TxtLocation.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocation_KeyPress);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(16, 28);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(82, 13);
            this.label4.TabIndex = 11;
            this.label4.Text = "Location Code :";
            // 
            // BtnExport
            // 
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.ForeColor = System.Drawing.Color.Blue;
            this.BtnExport.Location = new System.Drawing.Point(962, 24);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(91, 23);
            this.BtnExport.TabIndex = 10;
            this.BtnExport.Text = "Export &To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.ForeColor = System.Drawing.Color.Blue;
            this.BtnRefresh.Location = new System.Drawing.Point(860, 53);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(90, 23);
            this.BtnRefresh.TabIndex = 9;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // button2
            // 
            this.button2.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button2.ForeColor = System.Drawing.Color.Blue;
            this.button2.Location = new System.Drawing.Point(962, 53);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(91, 23);
            this.button2.TabIndex = 8;
            this.button2.Text = "&Print";
            this.button2.UseVisualStyleBackColor = true;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.ForeColor = System.Drawing.Color.Blue;
            this.BtnProcess.Location = new System.Drawing.Point(861, 24);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(89, 23);
            this.BtnProcess.TabIndex = 7;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // TxtCmbMonth
            // 
            this.TxtCmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.TxtCmbMonth.FormattingEnabled = true;
            this.TxtCmbMonth.Items.AddRange(new object[] {
            "Jan",
            "Feb",
            "Mar",
            "Apr",
            "May",
            "Jun",
            "Jul",
            "Aug",
            "Sep",
            "Oct",
            "Nov",
            "Dec"});
            this.TxtCmbMonth.Location = new System.Drawing.Point(680, 51);
            this.TxtCmbMonth.Name = "TxtCmbMonth";
            this.TxtCmbMonth.Size = new System.Drawing.Size(86, 21);
            this.TxtCmbMonth.TabIndex = 6;
            this.TxtCmbMonth.SelectedIndexChanged += new System.EventHandler(this.TxtCmbMonth_SelectedIndexChanged);
            // 
            // TxtYear
            // 
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Location = new System.Drawing.Point(679, 24);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(86, 20);
            this.TxtYear.TabIndex = 5;
            this.TxtYear.TextChanged += new System.EventHandler(this.TxtYear_TextChanged);
            this.TxtYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtYear_KeyPress);
            // 
            // TxtVenName
            // 
            this.TxtVenName.BackColor = System.Drawing.Color.Gainsboro;
            this.TxtVenName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVenName.Enabled = false;
            this.TxtVenName.Location = new System.Drawing.Point(175, 61);
            this.TxtVenName.Name = "TxtVenName";
            this.TxtVenName.Size = new System.Drawing.Size(218, 20);
            this.TxtVenName.TabIndex = 4;
            // 
            // TxtVenCo
            // 
            this.TxtVenCo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVenCo.Location = new System.Drawing.Point(99, 61);
            this.TxtVenCo.Name = "TxtVenCo";
            this.TxtVenCo.Size = new System.Drawing.Size(80, 20);
            this.TxtVenCo.TabIndex = 3;
            this.TxtVenCo.DoubleClick += new System.EventHandler(this.TxtVenCo_DoubleClick);
            this.TxtVenCo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtVenCo_KeyDown);
            this.TxtVenCo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtVenCo_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(636, 55);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(43, 13);
            this.label3.TabIndex = 2;
            this.label3.Text = "Month :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(643, 26);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(35, 13);
            this.label2.TabIndex = 1;
            this.label2.Text = "Year :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(22, 64);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(75, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "Vendor Code :";
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.GrdVendorRating);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox2.Location = new System.Drawing.Point(0, 104);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1146, 416);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GrdVendorRating
            // 
            this.GrdVendorRating.BackColor = System.Drawing.Color.White;
            this.GrdVendorRating.BackColorAlternate = System.Drawing.Color.Transparent;
            this.GrdVendorRating.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdVendorRating.BackColorFixed = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(224)))), ((int)(((byte)(192)))));
            this.GrdVendorRating.BackColorSel = System.Drawing.Color.LightCoral;
            this.GrdVendorRating.Cols = 11;
            this.GrdVendorRating.ColumnInfo = resources.GetString("GrdVendorRating.ColumnInfo");
            this.GrdVendorRating.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdVendorRating.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdVendorRating.ForeColor = System.Drawing.Color.Black;
            this.GrdVendorRating.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdVendorRating.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdVendorRating.GridColor = System.Drawing.Color.Wheat;
            this.GrdVendorRating.GridColorFixed = System.Drawing.Color.Black;
            this.GrdVendorRating.Location = new System.Drawing.Point(3, 16);
            this.GrdVendorRating.MergeCells = C1.Win.C1FlexGrid.Classic.MergeSettings.flexMergeFixedOnly;
            this.GrdVendorRating.Name = "GrdVendorRating";
            this.GrdVendorRating.NodeClosedPicture = null;
            this.GrdVendorRating.NodeOpenPicture = null;
            this.GrdVendorRating.OutlineCol = -1;
            this.GrdVendorRating.Rows = 2;
            this.GrdVendorRating.Size = new System.Drawing.Size(1140, 397);
            this.GrdVendorRating.StyleInfo = resources.GetString("GrdVendorRating.StyleInfo");
            this.GrdVendorRating.TabIndex = 223;
            this.GrdVendorRating.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.label11);
            this.groupBox3.Controls.Add(this.label13);
            this.groupBox3.Controls.Add(this.label10);
            this.groupBox3.Controls.Add(this.label12);
            this.groupBox3.Controls.Add(this.lblMainTitle);
            this.groupBox3.Controls.Add(this.label5);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox3.Location = new System.Drawing.Point(0, 520);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(1146, 95);
            this.groupBox3.TabIndex = 2;
            this.groupBox3.TabStop = false;
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Monotype Corsiva", 18F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.ForeColor = System.Drawing.Color.Red;
            this.label11.Location = new System.Drawing.Point(840, 45);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(293, 28);
            this.label11.TabIndex = 226;
            this.label11.Text = "D - Needs Improvement (<60)";
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Monotype Corsiva", 18F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.ForeColor = System.Drawing.Color.RoyalBlue;
            this.label13.Location = new System.Drawing.Point(650, 45);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(170, 28);
            this.label13.TabIndex = 228;
            this.label13.Text = "C - Good (60-79)";
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Monotype Corsiva", 18F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.Teal;
            this.label10.Location = new System.Drawing.Point(194, 45);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(205, 28);
            this.label10.TabIndex = 225;
            this.label10.Text = "A - Excellent (>=90)";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Monotype Corsiva", 18F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.ForeColor = System.Drawing.Color.DeepPink;
            this.label12.Location = new System.Drawing.Point(416, 45);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(222, 28);
            this.label12.TabIndex = 227;
            this.label12.Text = "B - Very Good (80-90)";
            // 
            // lblMainTitle
            // 
            this.lblMainTitle.AutoSize = true;
            this.lblMainTitle.Font = new System.Drawing.Font("Monotype Corsiva", 18F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblMainTitle.ForeColor = System.Drawing.Color.Blue;
            this.lblMainTitle.Location = new System.Drawing.Point(20, 45);
            this.lblMainTitle.Name = "lblMainTitle";
            this.lblMainTitle.Size = new System.Drawing.Size(159, 28);
            this.lblMainTitle.TabIndex = 224;
            this.lblMainTitle.Text = "Rating Scales  :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.ForeColor = System.Drawing.Color.Red;
            this.label5.Location = new System.Drawing.Point(244, 56);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(16, 13);
            this.label5.TabIndex = 19;
            this.label5.Text = "  :";
            // 
            // CmbVendorType
            // 
            this.CmbVendorType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbVendorType.FormattingEnabled = true;
            this.CmbVendorType.Items.AddRange(new object[] {
            "Supplier",
            "Subcontractor"});
            this.CmbVendorType.Location = new System.Drawing.Point(522, 23);
            this.CmbVendorType.Name = "CmbVendorType";
            this.CmbVendorType.Size = new System.Drawing.Size(95, 21);
            this.CmbVendorType.TabIndex = 14;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(442, 26);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(74, 13);
            this.label6.TabIndex = 15;
            this.label6.Text = "Vendor Type :";
            // 
            // FrmVendorRating
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1146, 615);
            this.Controls.Add(this.groupBox3);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmVendorRating";
            this.Text = "                                                                                 " +
    "                                                                         Vendor " +
    "Rating ";
            this.Load += new System.EventHandler(this.FrmVendorRating_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdVendorRating)).EndInit();
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.ComboBox TxtCmbMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.TextBox TxtVenName;
        private System.Windows.Forms.TextBox TxtVenCo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocation;
        private System.Windows.Forms.Label label4;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdVendorRating;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Label lblMainTitle;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.ComboBox CmbVendorType;
    }
}