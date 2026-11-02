namespace SWOT_MFG
{
    partial class SettingScreenNew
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(SettingScreenNew));
            this.BtnSave = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.ChkFlag = new System.Windows.Forms.CheckBox();
            this.label2 = new System.Windows.Forms.Label();
            this.GrpInvoice = new System.Windows.Forms.GroupBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.ChkInvoice = new System.Windows.Forms.CheckBox();
            this.LblInvoice = new System.Windows.Forms.Label();
            this.GrpInvoice.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // BtnSave
            // 
            this.BtnSave.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnSave.Image = ((System.Drawing.Image)(resources.GetObject("BtnSave.Image")));
            this.BtnSave.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnSave.Location = new System.Drawing.Point(165, 326);
            this.BtnSave.Name = "BtnSave";
            this.BtnSave.Size = new System.Drawing.Size(90, 27);
            this.BtnSave.TabIndex = 6790;
            this.BtnSave.Text = "&Save";
            this.BtnSave.UseVisualStyleBackColor = true;
            this.BtnSave.Click += new System.EventHandler(this.BtnSave_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnSubmit.Image = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.Image")));
            this.BtnSubmit.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnSubmit.Location = new System.Drawing.Point(258, 326);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(85, 27);
            this.BtnSubmit.TabIndex = 6789;
            this.BtnSubmit.Text = "         &Cancel";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            // 
            // ChkFlag
            // 
            this.ChkFlag.AutoSize = true;
            this.ChkFlag.Location = new System.Drawing.Point(232, 32);
            this.ChkFlag.Name = "ChkFlag";
            this.ChkFlag.Size = new System.Drawing.Size(15, 14);
            this.ChkFlag.TabIndex = 6791;
            this.ChkFlag.UseVisualStyleBackColor = true;
            this.ChkFlag.CheckedChanged += new System.EventHandler(this.ChkFlag_CheckedChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(11, 61);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(341, 15);
            this.label2.TabIndex = 409;
            this.label2.Text = "Single Po For Single Vendor Supplier/SubContractor";
            // 
            // GrpInvoice
            // 
            this.GrpInvoice.Controls.Add(this.groupBox2);
            this.GrpInvoice.Controls.Add(this.groupBox1);
            this.GrpInvoice.Controls.Add(this.BtnSave);
            this.GrpInvoice.Controls.Add(this.BtnSubmit);
            this.GrpInvoice.Location = new System.Drawing.Point(4, 4);
            this.GrpInvoice.Name = "GrpInvoice";
            this.GrpInvoice.Size = new System.Drawing.Size(654, 370);
            this.GrpInvoice.TabIndex = 6793;
            this.GrpInvoice.TabStop = false;
            this.GrpInvoice.Text = "Invoice";
            this.GrpInvoice.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.label2);
            this.groupBox2.Controls.Add(this.ChkFlag);
            this.groupBox2.Location = new System.Drawing.Point(8, 154);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(627, 100);
            this.groupBox2.TabIndex = 6797;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = "Supplier";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.ChkInvoice);
            this.groupBox1.Controls.Add(this.LblInvoice);
            this.groupBox1.Location = new System.Drawing.Point(8, 33);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(616, 100);
            this.groupBox1.TabIndex = 6796;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Invoice";
            // 
            // ChkInvoice
            // 
            this.ChkInvoice.AutoSize = true;
            this.ChkInvoice.Location = new System.Drawing.Point(194, 19);
            this.ChkInvoice.Name = "ChkInvoice";
            this.ChkInvoice.Size = new System.Drawing.Size(15, 14);
            this.ChkInvoice.TabIndex = 6794;
            this.ChkInvoice.UseVisualStyleBackColor = true;
            this.ChkInvoice.CheckedChanged += new System.EventHandler(this.checkBox1_CheckedChanged);
            // 
            // LblInvoice
            // 
            this.LblInvoice.AutoSize = true;
            this.LblInvoice.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInvoice.Location = new System.Drawing.Point(7, 16);
            this.LblInvoice.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblInvoice.Name = "LblInvoice";
            this.LblInvoice.Size = new System.Drawing.Size(180, 15);
            this.LblInvoice.TabIndex = 409;
            this.LblInvoice.Text = "Invoice/Multiple WorkOrder";
            // 
            // SettingScreenNew
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(693, 400);
            this.Controls.Add(this.GrpInvoice);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "SettingScreenNew";
            this.Tag = "SettingScreen";
            this.Text = "Setting Screen";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.SettingScreenNew_FormClosing);
            this.Load += new System.EventHandler(this.SettingScreenNew_Load);
            this.GrpInvoice.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnSave;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.CheckBox ChkFlag;
        private System.Windows.Forms.GroupBox GrpInvoice;
        private System.Windows.Forms.CheckBox ChkInvoice;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label LblInvoice;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox1;
    }
}