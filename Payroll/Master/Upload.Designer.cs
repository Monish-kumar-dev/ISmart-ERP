namespace SWOT_MFG
{
    partial class Upload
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Upload));
            this.LblFileNmae = new System.Windows.Forms.Label();
            this.TxtFileName = new System.Windows.Forms.TextBox();
            this.BtnBrowse = new System.Windows.Forms.Button();
            this.BtnPreview = new System.Windows.Forms.Button();
            this.BtnDownload = new System.Windows.Forms.Button();
            this.BtnUpload = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // LblFileNmae
            // 
            this.LblFileNmae.AutoSize = true;
            this.LblFileNmae.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFileNmae.Location = new System.Drawing.Point(66, 46);
            this.LblFileNmae.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFileNmae.Name = "LblFileNmae";
            this.LblFileNmae.Size = new System.Drawing.Size(78, 18);
            this.LblFileNmae.TabIndex = 5;
            this.LblFileNmae.Text = "File Name :";
            // 
            // TxtFileName
            // 
            this.TxtFileName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFileName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFileName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFileName.Location = new System.Drawing.Point(150, 43);
            this.TxtFileName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtFileName.Name = "TxtFileName";
            this.TxtFileName.ReadOnly = true;
            this.TxtFileName.Size = new System.Drawing.Size(428, 26);
            this.TxtFileName.TabIndex = 0;
            // 
            // BtnBrowse
            // 
            this.BtnBrowse.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnBrowse.BackgroundImage")));
            this.BtnBrowse.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnBrowse.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnBrowse.ForeColor = System.Drawing.Color.White;
            this.BtnBrowse.Location = new System.Drawing.Point(594, 39);
            this.BtnBrowse.Margin = new System.Windows.Forms.Padding(4);
            this.BtnBrowse.Name = "BtnBrowse";
            this.BtnBrowse.Size = new System.Drawing.Size(100, 34);
            this.BtnBrowse.TabIndex = 1;
            this.BtnBrowse.Text = "&Browse";
            this.BtnBrowse.UseVisualStyleBackColor = true;
            this.BtnBrowse.Click += new System.EventHandler(this.BtnBrowse_Click);
            // 
            // BtnPreview
            // 
            this.BtnPreview.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPreview.BackgroundImage")));
            this.BtnPreview.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPreview.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPreview.ForeColor = System.Drawing.Color.White;
            this.BtnPreview.Location = new System.Drawing.Point(694, 39);
            this.BtnPreview.Margin = new System.Windows.Forms.Padding(4);
            this.BtnPreview.Name = "BtnPreview";
            this.BtnPreview.Size = new System.Drawing.Size(100, 34);
            this.BtnPreview.TabIndex = 2;
            this.BtnPreview.Text = "&Preview";
            this.BtnPreview.UseVisualStyleBackColor = true;
            this.BtnPreview.Click += new System.EventHandler(this.BtnPreview_Click);
            // 
            // BtnDownload
            // 
            this.BtnDownload.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnDownload.BackgroundImage")));
            this.BtnDownload.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnDownload.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnDownload.ForeColor = System.Drawing.Color.White;
            this.BtnDownload.Location = new System.Drawing.Point(330, 97);
            this.BtnDownload.Margin = new System.Windows.Forms.Padding(4);
            this.BtnDownload.Name = "BtnDownload";
            this.BtnDownload.Size = new System.Drawing.Size(100, 34);
            this.BtnDownload.TabIndex = 3;
            this.BtnDownload.Text = "&Download";
            this.BtnDownload.UseVisualStyleBackColor = true;
            this.BtnDownload.Click += new System.EventHandler(this.BtnDownload_Click);
            // 
            // BtnUpload
            // 
            this.BtnUpload.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnUpload.BackgroundImage")));
            this.BtnUpload.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnUpload.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnUpload.ForeColor = System.Drawing.Color.White;
            this.BtnUpload.Location = new System.Drawing.Point(430, 97);
            this.BtnUpload.Margin = new System.Windows.Forms.Padding(4);
            this.BtnUpload.Name = "BtnUpload";
            this.BtnUpload.Size = new System.Drawing.Size(100, 34);
            this.BtnUpload.TabIndex = 4;
            this.BtnUpload.Text = "&Upload";
            this.BtnUpload.UseVisualStyleBackColor = true;
            this.BtnUpload.Click += new System.EventHandler(this.BtnUpload_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.BtnUpload);
            this.groupBox1.Controls.Add(this.LblFileNmae);
            this.groupBox1.Controls.Add(this.BtnDownload);
            this.groupBox1.Controls.Add(this.TxtFileName);
            this.groupBox1.Controls.Add(this.BtnPreview);
            this.groupBox1.Controls.Add(this.BtnBrowse);
            this.groupBox1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox1.Location = new System.Drawing.Point(11, 0);
            this.groupBox1.Margin = new System.Windows.Forms.Padding(4);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Padding = new System.Windows.Forms.Padding(4);
            this.groupBox1.Size = new System.Drawing.Size(861, 168);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // Upload
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(882, 174);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "Upload";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Upload";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.Upload_FormClosing);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Upload_KeyPress);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblFileNmae;
        private System.Windows.Forms.TextBox TxtFileName;
        private System.Windows.Forms.Button BtnBrowse;
        private System.Windows.Forms.Button BtnPreview;
        private System.Windows.Forms.Button BtnDownload;
        private System.Windows.Forms.Button BtnUpload;
        private System.Windows.Forms.GroupBox groupBox1;
    }
}