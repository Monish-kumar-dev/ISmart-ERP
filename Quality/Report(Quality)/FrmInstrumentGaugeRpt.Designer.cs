namespace SWOT_MFG
{
    partial class FrmInstrumentGaugeRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmInstrumentGaugeRpt));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblHp = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.label5 = new System.Windows.Forms.Label();
            this.CmbScheduleType = new System.Windows.Forms.ComboBox();
            this.txtinstrumentname = new System.Windows.Forms.TextBox();
            this.Lblinsgauge = new System.Windows.Forms.Label();
            this.txtinstrumentcode = new System.Windows.Forms.TextBox();
            this.Grdinsgaugerpt = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Grdinsgaugerpt)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.LblHp);
            this.groupBox1.Controls.Add(this.groupBox2);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.CmbScheduleType);
            this.groupBox1.Controls.Add(this.txtinstrumentname);
            this.groupBox1.Controls.Add(this.Lblinsgauge);
            this.groupBox1.Controls.Add(this.txtinstrumentcode);
            this.groupBox1.Location = new System.Drawing.Point(2, -2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(816, 448);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrint.BackgroundImage")));
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.White;
            this.BtnPrint.Location = new System.Drawing.Point(698, 52);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(75, 30);
            this.BtnPrint.TabIndex = 444;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = true;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(698, 19);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 30);
            this.BtnExport.TabIndex = 443;
            this.BtnExport.Text = "&Export To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(617, 52);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 442;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(617, 19);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 441;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblHp
            // 
            this.LblHp.AutoSize = true;
            this.LblHp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp.ForeColor = System.Drawing.Color.Blue;
            this.LblHp.Location = new System.Drawing.Point(270, 44);
            this.LblHp.Name = "LblHp";
            this.LblHp.Size = new System.Drawing.Size(105, 15);
            this.LblHp.TabIndex = 440;
            this.LblHp.Text = "Press F1 For Help";
            this.LblHp.Visible = false;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.Grdinsgaugerpt);
            this.groupBox2.Location = new System.Drawing.Point(5, 89);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(806, 353);
            this.groupBox2.TabIndex = 241;
            this.groupBox2.TabStop = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(405, 43);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(39, 15);
            this.label5.TabIndex = 240;
            this.label5.Text = "Type :";
            // 
            // CmbScheduleType
            // 
            this.CmbScheduleType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbScheduleType.FormattingEnabled = true;
            this.CmbScheduleType.Items.AddRange(new object[] {
            "Instrument",
            "Gauge"});
            this.CmbScheduleType.Location = new System.Drawing.Point(450, 41);
            this.CmbScheduleType.Name = "CmbScheduleType";
            this.CmbScheduleType.Size = new System.Drawing.Size(140, 21);
            this.CmbScheduleType.TabIndex = 239;
            this.CmbScheduleType.Tag = "";
            this.CmbScheduleType.SelectedIndexChanged += new System.EventHandler(this.CmbScheduleType_SelectedIndexChanged);
            // 
            // txtinstrumentname
            // 
            this.txtinstrumentname.BackColor = System.Drawing.Color.LightGray;
            this.txtinstrumentname.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtinstrumentname.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtinstrumentname.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtinstrumentname.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtinstrumentname.Location = new System.Drawing.Point(183, 42);
            this.txtinstrumentname.Margin = new System.Windows.Forms.Padding(4);
            this.txtinstrumentname.MaxLength = 100;
            this.txtinstrumentname.Name = "txtinstrumentname";
            this.txtinstrumentname.ReadOnly = true;
            this.txtinstrumentname.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtinstrumentname.Size = new System.Drawing.Size(80, 21);
            this.txtinstrumentname.TabIndex = 178;
            this.txtinstrumentname.TabStop = false;
            this.txtinstrumentname.Tag = "S Location Code";
            // 
            // Lblinsgauge
            // 
            this.Lblinsgauge.AutoSize = true;
            this.Lblinsgauge.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Lblinsgauge.Cursor = System.Windows.Forms.Cursors.Default;
            this.Lblinsgauge.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblinsgauge.ForeColor = System.Drawing.Color.Black;
            this.Lblinsgauge.Location = new System.Drawing.Point(8, 44);
            this.Lblinsgauge.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.Lblinsgauge.Name = "Lblinsgauge";
            this.Lblinsgauge.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.Lblinsgauge.Size = new System.Drawing.Size(103, 15);
            this.Lblinsgauge.TabIndex = 177;
            this.Lblinsgauge.Text = "Instrument Code :";
            // 
            // txtinstrumentcode
            // 
            this.txtinstrumentcode.BackColor = System.Drawing.Color.White;
            this.txtinstrumentcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtinstrumentcode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtinstrumentcode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtinstrumentcode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtinstrumentcode.Location = new System.Drawing.Point(112, 42);
            this.txtinstrumentcode.Margin = new System.Windows.Forms.Padding(4);
            this.txtinstrumentcode.MaxLength = 100;
            this.txtinstrumentcode.Name = "txtinstrumentcode";
            this.txtinstrumentcode.ReadOnly = true;
            this.txtinstrumentcode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtinstrumentcode.Size = new System.Drawing.Size(72, 21);
            this.txtinstrumentcode.TabIndex = 176;
            this.txtinstrumentcode.TabStop = false;
            this.txtinstrumentcode.Tag = "S Location Code";
            this.txtinstrumentcode.DoubleClick += new System.EventHandler(this.txtinstrumentcode_DoubleClick);
            this.txtinstrumentcode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtinstrumentcode_KeyDown);
            this.txtinstrumentcode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtinstrumentcode_KeyPress);
            // 
            // Grdinsgaugerpt
            // 
            this.Grdinsgaugerpt.BackColor = System.Drawing.Color.LightGray;
            this.Grdinsgaugerpt.ColumnInfo = "0,0,0,0,0,95,Columns:";
            this.Grdinsgaugerpt.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Grdinsgaugerpt.Location = new System.Drawing.Point(4, 19);
            this.Grdinsgaugerpt.Name = "Grdinsgaugerpt";
            this.Grdinsgaugerpt.Rows.Count = 1;
            this.Grdinsgaugerpt.Rows.DefaultSize = 19;
            this.Grdinsgaugerpt.Size = new System.Drawing.Size(792, 324);
            this.Grdinsgaugerpt.StyleInfo = resources.GetString("Grdinsgaugerpt.StyleInfo");
            this.Grdinsgaugerpt.TabIndex = 261;
            // 
            // FrmInstrumentGaugeRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(820, 445);
            this.Controls.Add(this.groupBox1);
            this.Name = "FrmInstrumentGaugeRpt";
            this.Text = "FrmInstrumentGaugeRpt";
            this.Load += new System.EventHandler(this.FrmInstrumentGaugeRpt_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.Grdinsgaugerpt)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        public System.Windows.Forms.Label Lblinsgauge;
        public System.Windows.Forms.TextBox txtinstrumentcode;
        public System.Windows.Forms.TextBox txtinstrumentname;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.ComboBox CmbScheduleType;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label LblHp;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private C1.Win.C1FlexGrid.C1FlexGrid Grdinsgaugerpt;
    }
}