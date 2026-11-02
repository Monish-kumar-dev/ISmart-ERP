namespace SWOT_MFG
{
    partial class FrmTrainingCertificate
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTrainingCertificate));
            this.GrpPOSumRpt = new System.Windows.Forms.GroupBox();
            this.panel1 = new System.Windows.Forms.Panel();
            this.lblHelp = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.label4 = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.GrpPOSumRpt.SuspendLayout();
            this.panel1.SuspendLayout();
            this.SuspendLayout();
            // 
            // GrpPOSumRpt
            // 
            this.GrpPOSumRpt.Controls.Add(this.panel1);
            this.GrpPOSumRpt.Location = new System.Drawing.Point(-2, 1);
            this.GrpPOSumRpt.Name = "GrpPOSumRpt";
            this.GrpPOSumRpt.Size = new System.Drawing.Size(520, 171);
            this.GrpPOSumRpt.TabIndex = 0;
            this.GrpPOSumRpt.TabStop = false;
            // 
            // panel1
            // 
            this.panel1.BackColor = System.Drawing.SystemColors.GradientInactiveCaption;
            this.panel1.Controls.Add(this.lblHelp);
            this.panel1.Controls.Add(this.label3);
            this.panel1.Controls.Add(this.TxtLocationName);
            this.panel1.Controls.Add(this.TxtLocationCode);
            this.panel1.Controls.Add(this.btnRefresh);
            this.panel1.Controls.Add(this.label4);
            this.panel1.Controls.Add(this.BtnProcess);
            this.panel1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.panel1.Location = new System.Drawing.Point(3, 17);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(514, 151);
            this.panel1.TabIndex = 110;
            this.panel1.Paint += new System.Windows.Forms.PaintEventHandler(this.panel1_Paint);
            // 
            // lblHelp
            // 
            this.lblHelp.AutoSize = true;
            this.lblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp.Location = new System.Drawing.Point(391, 42);
            this.lblHelp.Name = "lblHelp";
            this.lblHelp.Size = new System.Drawing.Size(105, 15);
            this.lblHelp.TabIndex = 121;
            this.lblHelp.Text = "Press F1 For Help";
            this.lblHelp.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(376, 42);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 113;
            this.label3.Text = "*";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(226, 39);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(146, 21);
            this.TxtLocationName.TabIndex = 112;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(147, 39);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(80, 21);
            this.TxtLocationCode.TabIndex = 111;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnRefresh.Location = new System.Drawing.Point(226, 87);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(100, 25);
            this.btnRefresh.TabIndex = 0;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // label4
            // 
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(64, 41);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(78, 19);
            this.label4.TabIndex = 3;
            this.label4.Text = "Employee :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.Location = new System.Drawing.Point(122, 87);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 25);
            this.BtnProcess.TabIndex = 0;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // FrmTrainingCertificate
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(515, 170);
            this.Controls.Add(this.GrpPOSumRpt);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTrainingCertificate";
            this.Text = "Training Certificate";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmInspectionDetails_FormClosing);
            this.Load += new System.EventHandler(this.FrmInspectionDetails_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmInspectionDetails_KeyPress);
            this.GrpPOSumRpt.ResumeLayout(false);
            this.panel1.ResumeLayout(false);
            this.panel1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpPOSumRpt;
        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label lblHelp;
    }
}