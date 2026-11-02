namespace SWOT_MFG
{
    partial class FrmCategoryStockValuation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCategoryStockValuation));
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.Cmbmonth = new System.Windows.Forms.ComboBox();
            this.ChkStateAll = new System.Windows.Forms.CheckBox();
            this.listBox2 = new System.Windows.Forms.CheckedListBox();
            this.listBox1 = new System.Windows.Forms.CheckedListBox();
            this.button2 = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.GrdSummary = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.TxtLocationCode);
            this.groupBox2.Controls.Add(this.TxtTo);
            this.groupBox2.Controls.Add(this.TxtFrom);
            this.groupBox2.Controls.Add(this.label2);
            this.groupBox2.Controls.Add(this.TxtYear);
            this.groupBox2.Controls.Add(this.label4);
            this.groupBox2.Controls.Add(this.Cmbmonth);
            this.groupBox2.Controls.Add(this.ChkStateAll);
            this.groupBox2.Controls.Add(this.listBox2);
            this.groupBox2.Controls.Add(this.listBox1);
            this.groupBox2.Controls.Add(this.button2);
            this.groupBox2.Controls.Add(this.button1);
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox2.Location = new System.Drawing.Point(0, 0);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1119, 82);
            this.groupBox2.TabIndex = 442;
            this.groupBox2.TabStop = false;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(12, 17);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(66, 22);
            this.TxtLocationCode.TabIndex = 6806;
            this.TxtLocationCode.Visible = false;
            // 
            // TxtTo
            // 
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(6, 16);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(66, 22);
            this.TxtTo.TabIndex = 6805;
            this.TxtTo.Visible = false;
            // 
            // TxtFrom
            // 
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(12, 16);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(66, 22);
            this.TxtFrom.TabIndex = 6804;
            this.TxtFrom.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(503, 19);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(43, 16);
            this.label2.TabIndex = 6803;
            this.label2.Text = "Year :";
            // 
            // TxtYear
            // 
            this.TxtYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(548, 17);
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(66, 22);
            this.TxtYear.TabIndex = 6802;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(270, 19);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(50, 16);
            this.label4.TabIndex = 6801;
            this.label4.Text = "Month :";
            // 
            // Cmbmonth
            // 
            this.Cmbmonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.Cmbmonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Cmbmonth.FormattingEnabled = true;
            this.Cmbmonth.Items.AddRange(new object[] {
            "January",
            "February",
            "March",
            "April",
            "May",
            "June",
            "July",
            "August",
            "September",
            "October",
            "November",
            "December"});
            this.Cmbmonth.Location = new System.Drawing.Point(325, 17);
            this.Cmbmonth.Name = "Cmbmonth";
            this.Cmbmonth.Size = new System.Drawing.Size(156, 24);
            this.Cmbmonth.TabIndex = 6800;
            this.Cmbmonth.SelectedIndexChanged += new System.EventHandler(this.Cmbmonth_SelectedIndexChanged);
            // 
            // ChkStateAll
            // 
            this.ChkStateAll.AutoSize = true;
            this.ChkStateAll.Location = new System.Drawing.Point(12, 48);
            this.ChkStateAll.Name = "ChkStateAll";
            this.ChkStateAll.Size = new System.Drawing.Size(37, 17);
            this.ChkStateAll.TabIndex = 6784;
            this.ChkStateAll.Text = "All";
            this.ChkStateAll.UseVisualStyleBackColor = true;
            this.ChkStateAll.Visible = false;
            this.ChkStateAll.CheckedChanged += new System.EventHandler(this.ChkStateAll_CheckedChanged);
            // 
            // listBox2
            // 
            this.listBox2.FormattingEnabled = true;
            this.listBox2.Location = new System.Drawing.Point(6, 8);
            this.listBox2.Name = "listBox2";
            this.listBox2.Size = new System.Drawing.Size(81, 34);
            this.listBox2.TabIndex = 6783;
            this.listBox2.Visible = false;
            this.listBox2.Validated += new System.EventHandler(this.listBox2_Validated);
            // 
            // listBox1
            // 
            this.listBox1.FormattingEnabled = true;
            this.listBox1.Location = new System.Drawing.Point(12, 19);
            this.listBox1.Name = "listBox1";
            this.listBox1.Size = new System.Drawing.Size(60, 19);
            this.listBox1.TabIndex = 6782;
            this.listBox1.Visible = false;
            this.listBox1.Validated += new System.EventHandler(this.listBox1_Validated);
            // 
            // button2
            // 
            this.button2.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button2.Image = ((System.Drawing.Image)(resources.GetObject("button2.Image")));
            this.button2.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button2.Location = new System.Drawing.Point(905, 15);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(90, 27);
            this.button2.TabIndex = 450;
            this.button2.Text = "&Export";
            this.button2.UseVisualStyleBackColor = true;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.Image = ((System.Drawing.Image)(resources.GetObject("button1.Image")));
            this.button1.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button1.Location = new System.Drawing.Point(809, 15);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(90, 27);
            this.button1.TabIndex = 449;
            this.button1.Text = "&Refresh";
            this.button1.UseVisualStyleBackColor = true;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnSubmit.Image = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.Image")));
            this.BtnSubmit.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnSubmit.Location = new System.Drawing.Point(713, 15);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(90, 27);
            this.BtnSubmit.TabIndex = 446;
            this.BtnSubmit.Text = "&Process";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // GrdSummary
            // 
            this.GrdSummary.AllowEditing = false;
            this.GrdSummary.BackColor = System.Drawing.Color.White;
            this.GrdSummary.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.Light3D;
            this.GrdSummary.ColumnInfo = resources.GetString("GrdSummary.ColumnInfo");
            this.GrdSummary.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdSummary.ForeColor = System.Drawing.Color.Black;
            this.GrdSummary.Location = new System.Drawing.Point(3, 16);
            this.GrdSummary.Name = "GrdSummary";
            this.GrdSummary.Rows.Count = 1;
            this.GrdSummary.Rows.DefaultSize = 20;
            this.GrdSummary.Size = new System.Drawing.Size(1113, 415);
            this.GrdSummary.StyleInfo = resources.GetString("GrdSummary.StyleInfo");
            this.GrdSummary.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdSummary.TabIndex = 443;
            this.GrdSummary.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdSummary_KeyDown);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.GrdSummary);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox1.Location = new System.Drawing.Point(0, 82);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1119, 434);
            this.groupBox1.TabIndex = 444;
            this.groupBox1.TabStop = false;
            // 
            // FrmCategoryStockValuation
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1119, 516);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.groupBox2);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCategoryStockValuation";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Tag = "Category Wise Valuation";
            this.Text = "Category Wise Valuation";
            this.Load += new System.EventHandler(this.FrmStockSummary_Load);
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button button1;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSummary;
        private System.Windows.Forms.CheckedListBox listBox1;
        private System.Windows.Forms.CheckedListBox listBox2;
        private System.Windows.Forms.CheckBox ChkStateAll;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox Cmbmonth;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;

    }
}