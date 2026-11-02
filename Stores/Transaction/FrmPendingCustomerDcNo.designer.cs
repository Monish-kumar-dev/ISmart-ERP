namespace SWOT_MFG
{
    partial class FrmPendingCustomerDcNo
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPendingCustomerDcNo));
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.FlxInvoiceApp = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnCustomerPOOk = new System.Windows.Forms.Button();
            this.Btncancel = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.FlxInvoiceApp)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(417, 12);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(93, 29);
            this.BtnRefresh.TabIndex = 442;
            this.BtnRefresh.Text = "Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // FlxInvoiceApp
            // 
            this.FlxInvoiceApp.ColumnInfo = resources.GetString("FlxInvoiceApp.ColumnInfo");
            this.FlxInvoiceApp.Location = new System.Drawing.Point(11, 58);
            this.FlxInvoiceApp.Name = "FlxInvoiceApp";
            this.FlxInvoiceApp.Rows.Count = 1;
            this.FlxInvoiceApp.Rows.DefaultSize = 19;
            this.FlxInvoiceApp.Size = new System.Drawing.Size(567, 157);
            this.FlxInvoiceApp.TabIndex = 443;
            // 
            // BtnCustomerPOOk
            // 
            this.BtnCustomerPOOk.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnCustomerPOOk.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCustomerPOOk.BackgroundImage")));
            this.BtnCustomerPOOk.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCustomerPOOk.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCustomerPOOk.ForeColor = System.Drawing.Color.White;
            this.BtnCustomerPOOk.Location = new System.Drawing.Point(189, 221);
            this.BtnCustomerPOOk.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCustomerPOOk.Name = "BtnCustomerPOOk";
            this.BtnCustomerPOOk.Size = new System.Drawing.Size(99, 34);
            this.BtnCustomerPOOk.TabIndex = 926;
            this.BtnCustomerPOOk.Text = "&Update";
            this.BtnCustomerPOOk.UseVisualStyleBackColor = false;
            this.BtnCustomerPOOk.Click += new System.EventHandler(this.BtnCustomerPOOk_Click);
            // 
            // Btncancel
            // 
            this.Btncancel.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Btncancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btncancel.BackgroundImage")));
            this.Btncancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btncancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btncancel.ForeColor = System.Drawing.Color.White;
            this.Btncancel.Location = new System.Drawing.Point(289, 221);
            this.Btncancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.Btncancel.Name = "Btncancel";
            this.Btncancel.Size = new System.Drawing.Size(103, 34);
            this.Btncancel.TabIndex = 927;
            this.Btncancel.Text = "&Cancel";
            this.Btncancel.UseVisualStyleBackColor = false;
            // 
            // FrmPendingCustomerDcNo
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(591, 282);
            this.Controls.Add(this.Btncancel);
            this.Controls.Add(this.BtnCustomerPOOk);
            this.Controls.Add(this.FlxInvoiceApp);
            this.Controls.Add(this.BtnRefresh);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPendingCustomerDcNo";
            this.Tag = "Pending Customer Dc No";
            this.Text = "Pending Customer Dc No";
            this.Load += new System.EventHandler(this.FrmInvoiceApproval_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlxInvoiceApp)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnRefresh;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxInvoiceApp;
        private System.Windows.Forms.Button BtnCustomerPOOk;
        private System.Windows.Forms.Button Btncancel;
    }
}