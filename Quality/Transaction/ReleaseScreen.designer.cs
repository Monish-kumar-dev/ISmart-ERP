namespace SWOT_MFG
{
    partial class ReleaseScreen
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(ReleaseScreen));
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnGet = new System.Windows.Forms.Button();
            this.GridRelease = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.TxtlocationCode = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtvendorCode = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtvendorName = new System.Windows.Forms.TextBox();
            this.lblhelp = new System.Windows.Forms.Label();
            this.lblhelp1 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GridRelease)).BeginInit();
            this.SuspendLayout();
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Select",
            "Subcontractor Inspection",
            "Supplier Inspection",
            "Subcontractor GRN",
            "Supplier GRN",
            "Supplier Return Inspection",
            "Inprocess Inspection"});
            this.CmbType.Location = new System.Drawing.Point(68, 31);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(207, 23);
            this.CmbType.TabIndex = 1;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(21, 35);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(39, 15);
            this.label1.TabIndex = 2;
            this.label1.Text = "Type :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.Black;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(534, 502);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(117, 39);
            this.BtnSubmit.TabIndex = 6;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.Black;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(651, 502);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(117, 39);
            this.BtnCancel.TabIndex = 7;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.Black;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(956, 30);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 8;
            this.BtnGet.Text = "&Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // GridRelease
            // 
            this.GridRelease.ColumnInfo = resources.GetString("GridRelease.ColumnInfo");
            this.GridRelease.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridRelease.Location = new System.Drawing.Point(14, 67);
            this.GridRelease.Name = "GridRelease";
            this.GridRelease.Rows.Count = 2;
            this.GridRelease.Rows.DefaultSize = 20;
            this.GridRelease.Size = new System.Drawing.Size(1138, 428);
            this.GridRelease.StyleInfo = resources.GetString("GridRelease.StyleInfo");
            this.GridRelease.TabIndex = 9;
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.Black;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(1039, 30);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 10;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // TxtlocationCode
            // 
            this.TxtlocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtlocationCode.Location = new System.Drawing.Point(367, 32);
            this.TxtlocationCode.Name = "TxtlocationCode";
            this.TxtlocationCode.Size = new System.Drawing.Size(154, 21);
            this.TxtlocationCode.TabIndex = 11;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(292, 35);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(60, 15);
            this.label2.TabIndex = 12;
            this.label2.Text = "Location :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(595, 33);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(92, 15);
            this.label3.TabIndex = 14;
            this.label3.Text = "Vendor  Name :";
            // 
            // TxtvendorCode
            // 
            this.TxtvendorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtvendorCode.Location = new System.Drawing.Point(696, 31);
            this.TxtvendorCode.Name = "TxtvendorCode";
            this.TxtvendorCode.Size = new System.Drawing.Size(154, 21);
            this.TxtvendorCode.TabIndex = 13;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Location = new System.Drawing.Point(367, 32);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(154, 21);
            this.TxtLocationName.TabIndex = 15;
            this.TxtLocationName.DoubleClick += new System.EventHandler(this.TxtLocationName_DoubleClick);
            this.TxtLocationName.Enter += new System.EventHandler(this.TxtLocationName_Enter);
            this.TxtLocationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtvendorName_KeyDown);
            this.TxtLocationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationName_KeyPress);
            this.TxtLocationName.Leave += new System.EventHandler(this.TxtLocationName_Leave);
            // 
            // TxtvendorName
            // 
            this.TxtvendorName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtvendorName.Location = new System.Drawing.Point(696, 31);
            this.TxtvendorName.Name = "TxtvendorName";
            this.TxtvendorName.Size = new System.Drawing.Size(154, 21);
            this.TxtvendorName.TabIndex = 16;
            this.TxtvendorName.DoubleClick += new System.EventHandler(this.TxtvendorName_DoubleClick);
            this.TxtvendorName.Enter += new System.EventHandler(this.TxtvendorName_Enter);
            this.TxtvendorName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtvendorName_KeyDown);
            this.TxtvendorName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtvendorName_KeyPress);
            this.TxtvendorName.Leave += new System.EventHandler(this.TxtvendorName_Leave);
            // 
            // lblhelp
            // 
            this.lblhelp.AutoSize = true;
            this.lblhelp.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lblhelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp.Location = new System.Drawing.Point(527, 36);
            this.lblhelp.Name = "lblhelp";
            this.lblhelp.Size = new System.Drawing.Size(58, 15);
            this.lblhelp.TabIndex = 161;
            this.lblhelp.Text = "Press F1 ";
            this.lblhelp.Visible = false;
            // 
            // lblhelp1
            // 
            this.lblhelp1.AutoSize = true;
            this.lblhelp1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lblhelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp1.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp1.Location = new System.Drawing.Point(856, 35);
            this.lblhelp1.Name = "lblhelp1";
            this.lblhelp1.Size = new System.Drawing.Size(58, 15);
            this.lblhelp1.TabIndex = 162;
            this.lblhelp1.Text = "Press F1 ";
            this.lblhelp1.Visible = false;
            // 
            // ReleaseScreen
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1153, 544);
            this.Controls.Add(this.lblhelp1);
            this.Controls.Add(this.lblhelp);
            this.Controls.Add(this.TxtvendorName);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.TxtvendorCode);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.TxtlocationCode);
            this.Controls.Add(this.BtnRefresh);
            this.Controls.Add(this.GridRelease);
            this.Controls.Add(this.BtnGet);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.CmbType);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "ReleaseScreen";
            this.Text = "Lock Release";
            this.Load += new System.EventHandler(this.ReleaseScreen_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GridRelease)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnGet;
        private C1.Win.C1FlexGrid.C1FlexGrid GridRelease;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.TextBox TxtlocationCode;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtvendorCode;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtvendorName;
        private System.Windows.Forms.Label lblhelp;
        private System.Windows.Forms.Label lblhelp1;
    }
}