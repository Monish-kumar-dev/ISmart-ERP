namespace SWOT_MFG
{
    partial class PTReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(PTReport));
            this.c1FlexGrid1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.CmbQuarter = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this._btnPrint = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).BeginInit();
            this.SuspendLayout();
            // 
            // c1FlexGrid1
            // 
            this.c1FlexGrid1.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Columns;
            this.c1FlexGrid1.ColumnInfo = resources.GetString("c1FlexGrid1.ColumnInfo");
            this.c1FlexGrid1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.c1FlexGrid1.Location = new System.Drawing.Point(1, 51);
            this.c1FlexGrid1.Name = "c1FlexGrid1";
            this.c1FlexGrid1.Rows.DefaultSize = 20;
            this.c1FlexGrid1.Size = new System.Drawing.Size(1365, 543);
            this.c1FlexGrid1.StyleInfo = resources.GetString("c1FlexGrid1.StyleInfo");
            this.c1FlexGrid1.TabIndex = 0;
            // 
            // CmbQuarter
            // 
            this.CmbQuarter.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbQuarter.FormattingEnabled = true;
            this.CmbQuarter.Items.AddRange(new object[] {
            "1st Quarter",
            "2nd Quarter"});
            this.CmbQuarter.Location = new System.Drawing.Point(205, 15);
            this.CmbQuarter.Name = "CmbQuarter";
            this.CmbQuarter.Size = new System.Drawing.Size(140, 23);
            this.CmbQuarter.TabIndex = 1;
            this.CmbQuarter.SelectedIndexChanged += new System.EventHandler(this.CmbQuarter_SelectedIndexChanged);
            this.CmbQuarter.TextChanged += new System.EventHandler(this.CmbQuarter_TextChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(143, 20);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(54, 15);
            this.label1.TabIndex = 2;
            this.label1.Text = "Quarter :";
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.ForeColor = System.Drawing.Color.Black;
            this.button1.Location = new System.Drawing.Point(437, 12);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(93, 29);
            this.button1.TabIndex = 3;
            this.button1.Text = "Refresh";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1103, 9);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(93, 29);
            this.BtnExport.TabIndex = 428;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // CmbPrint
            // 
            this.CmbPrint.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(955, 11);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(140, 23);
            this.CmbPrint.TabIndex = 427;
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Location = new System.Drawing.Point(1205, 9);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(93, 29);
            this._btnPrint.TabIndex = 429;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // PTReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1370, 602);
            this.Controls.Add(this._btnPrint);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.CmbQuarter);
            this.Controls.Add(this.c1FlexGrid1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "PTReport";
            this.Text = "PTReport";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.PTReport_FormClosing);
            this.Load += new System.EventHandler(this.PTReport_Load);
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid c1FlexGrid1;
        private System.Windows.Forms.ComboBox CmbQuarter;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.Button _btnPrint;
    }
}