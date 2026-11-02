namespace SWOT_MFG
{
    partial class FrmSettingScreen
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSettingScreen));
            this.label1 = new System.Windows.Forms.Label();
            this.CmbBudget = new System.Windows.Forms.ComboBox();
            this.CmbAccSerialNo = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.CmbAccApplicable = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.label4 = new System.Windows.Forms.Label();
            this.CmbLedgerMap = new System.Windows.Forms.ComboBox();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(151, 12);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(52, 15);
            this.label1.TabIndex = 1;
            this.label1.Text = "Budget :";
            // 
            // CmbBudget
            // 
            this.CmbBudget.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbBudget.FormattingEnabled = true;
            this.CmbBudget.Items.AddRange(new object[] {
            "Year",
            "Financial Year"});
            this.CmbBudget.Location = new System.Drawing.Point(206, 11);
            this.CmbBudget.Name = "CmbBudget";
            this.CmbBudget.Size = new System.Drawing.Size(121, 21);
            this.CmbBudget.TabIndex = 3;
            // 
            // CmbAccSerialNo
            // 
            this.CmbAccSerialNo.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbAccSerialNo.FormattingEnabled = true;
            this.CmbAccSerialNo.Items.AddRange(new object[] {
            "Monthly",
            "Yearly"});
            this.CmbAccSerialNo.Location = new System.Drawing.Point(206, 39);
            this.CmbAccSerialNo.Name = "CmbAccSerialNo";
            this.CmbAccSerialNo.Size = new System.Drawing.Size(121, 21);
            this.CmbAccSerialNo.TabIndex = 4;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(87, 40);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(116, 15);
            this.label2.TabIndex = 5;
            this.label2.Text = "Accounts Serial No :";
            // 
            // CmbAccApplicable
            // 
            this.CmbAccApplicable.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbAccApplicable.FormattingEnabled = true;
            this.CmbAccApplicable.Items.AddRange(new object[] {
            "Yes",
            "No"});
            this.CmbAccApplicable.Location = new System.Drawing.Point(206, 67);
            this.CmbAccApplicable.Name = "CmbAccApplicable";
            this.CmbAccApplicable.Size = new System.Drawing.Size(121, 21);
            this.CmbAccApplicable.TabIndex = 6;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(81, 68);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(122, 15);
            this.label3.TabIndex = 7;
            this.label3.Text = "Accounts Applicable :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(204, 149);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 328;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(104, 149);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(94, 34);
            this.BtnSubmit.TabIndex = 327;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(39, 96);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(164, 15);
            this.label4.TabIndex = 330;
            this.label4.Text = "Ledger Mapping Applicable :";
            // 
            // CmbLedgerMap
            // 
            this.CmbLedgerMap.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbLedgerMap.FormattingEnabled = true;
            this.CmbLedgerMap.Items.AddRange(new object[] {
            "Yes",
            "No"});
            this.CmbLedgerMap.Location = new System.Drawing.Point(206, 95);
            this.CmbLedgerMap.Name = "CmbLedgerMap";
            this.CmbLedgerMap.Size = new System.Drawing.Size(121, 21);
            this.CmbLedgerMap.TabIndex = 329;
            // 
            // FrmSettingScreen
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(408, 193);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.CmbLedgerMap);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.CmbAccApplicable);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.CmbAccSerialNo);
            this.Controls.Add(this.CmbBudget);
            this.Controls.Add(this.label1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSettingScreen";
            this.Text = "SETTING SCREEN";
            this.Load += new System.EventHandler(this.FrmSettingScreen_Load);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbBudget;
        private System.Windows.Forms.ComboBox CmbAccSerialNo;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox CmbAccApplicable;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox CmbLedgerMap;

    }
}