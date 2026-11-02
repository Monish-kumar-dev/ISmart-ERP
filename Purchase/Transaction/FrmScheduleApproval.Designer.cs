namespace SWOT_MFG
{
    partial class FrmScheduleApproval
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmScheduleApproval));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.Chkselectall = new System.Windows.Forms.CheckBox();
            this.TxtvendorCode = new System.Windows.Forms.TextBox();
            this.TxtvendorName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtschNo = new System.Windows.Forms.TextBox();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.FlxScheduleApproval = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.CmbVendor = new System.Windows.Forms.ComboBox();
            this.LblVendor = new System.Windows.Forms.Label();
            this.LblType = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.button2 = new System.Windows.Forms.Button();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxScheduleApproval)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.Chkselectall);
            this.groupBox1.Controls.Add(this.TxtvendorCode);
            this.groupBox1.Controls.Add(this.TxtvendorName);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtschNo);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.FlxScheduleApproval);
            this.groupBox1.Controls.Add(this.CmbVendor);
            this.groupBox1.Controls.Add(this.LblVendor);
            this.groupBox1.Controls.Add(this.LblType);
            this.groupBox1.Controls.Add(this.CmbType);
            this.groupBox1.Location = new System.Drawing.Point(1, 1);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1072, 489);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // Chkselectall
            // 
            this.Chkselectall.AutoSize = true;
            this.Chkselectall.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Chkselectall.Location = new System.Drawing.Point(805, 40);
            this.Chkselectall.Name = "Chkselectall";
            this.Chkselectall.Size = new System.Drawing.Size(86, 19);
            this.Chkselectall.TabIndex = 666;
            this.Chkselectall.Text = "Select All";
            this.Chkselectall.UseVisualStyleBackColor = true;
            this.Chkselectall.CheckedChanged += new System.EventHandler(this.Chkselectall_CheckedChanged);
            // 
            // TxtvendorCode
            // 
            this.TxtvendorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtvendorCode.Location = new System.Drawing.Point(461, 55);
            this.TxtvendorCode.Name = "TxtvendorCode";
            this.TxtvendorCode.ReadOnly = true;
            this.TxtvendorCode.Size = new System.Drawing.Size(78, 20);
            this.TxtvendorCode.TabIndex = 665;
            this.TxtvendorCode.DoubleClick += new System.EventHandler(this.TxtvendorCode_DoubleClick);
            this.TxtvendorCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtvendorCode_KeyDown);
            this.TxtvendorCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtvendorCode_KeyPress);
            // 
            // TxtvendorName
            // 
            this.TxtvendorName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtvendorName.Location = new System.Drawing.Point(538, 55);
            this.TxtvendorName.Name = "TxtvendorName";
            this.TxtvendorName.ReadOnly = true;
            this.TxtvendorName.Size = new System.Drawing.Size(179, 20);
            this.TxtvendorName.TabIndex = 664;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(367, 57);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(89, 15);
            this.label3.TabIndex = 663;
            this.label3.Text = "Vendor Name :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(383, 32);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(75, 13);
            this.label1.TabIndex = 662;
            this.label1.Text = "Schedule No :";
            // 
            // TxtschNo
            // 
            this.TxtschNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtschNo.Location = new System.Drawing.Point(460, 29);
            this.TxtschNo.Name = "TxtschNo";
            this.TxtschNo.Size = new System.Drawing.Size(170, 20);
            this.TxtschNo.TabIndex = 661;
            this.TxtschNo.DoubleClick += new System.EventHandler(this.TxtschNo_DoubleClick);
            this.TxtschNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtschNo_KeyDown);
            this.TxtschNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtschNo_KeyPress);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(913, 33);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 660;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.White;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(997, 33);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 659;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // FlxScheduleApproval
            // 
            this.FlxScheduleApproval.AllowEditing = false;
            this.FlxScheduleApproval.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlxScheduleApproval.ColumnInfo = resources.GetString("FlxScheduleApproval.ColumnInfo");
            this.FlxScheduleApproval.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxScheduleApproval.Location = new System.Drawing.Point(6, 81);
            this.FlxScheduleApproval.Name = "FlxScheduleApproval";
            this.FlxScheduleApproval.Rows.Count = 2;
            this.FlxScheduleApproval.Rows.DefaultSize = 20;
            this.FlxScheduleApproval.Size = new System.Drawing.Size(1058, 403);
            this.FlxScheduleApproval.StyleInfo = resources.GetString("FlxScheduleApproval.StyleInfo");
            this.FlxScheduleApproval.TabIndex = 4;
            this.FlxScheduleApproval.TabStop = false;
            this.FlxScheduleApproval.Click += new System.EventHandler(this.FlxScheduleApproval_Click);
            this.FlxScheduleApproval.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxScheduleApproval_MouseClick);
            // 
            // CmbVendor
            // 
            this.CmbVendor.FormattingEnabled = true;
            this.CmbVendor.Location = new System.Drawing.Point(935, 19);
            this.CmbVendor.Name = "CmbVendor";
            this.CmbVendor.Size = new System.Drawing.Size(121, 21);
            this.CmbVendor.TabIndex = 3;
            this.CmbVendor.Visible = false;
            this.CmbVendor.SelectedIndexChanged += new System.EventHandler(this.CmbVendor_SelectedIndexChanged);
            this.CmbVendor.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbVendor_KeyDown);
            this.CmbVendor.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbVendor_KeyPress);
            // 
            // LblVendor
            // 
            this.LblVendor.AutoSize = true;
            this.LblVendor.Location = new System.Drawing.Point(882, 22);
            this.LblVendor.Name = "LblVendor";
            this.LblVendor.Size = new System.Drawing.Size(47, 13);
            this.LblVendor.TabIndex = 2;
            this.LblVendor.Text = "Vendor :";
            this.LblVendor.Visible = false;
            // 
            // LblType
            // 
            this.LblType.AutoSize = true;
            this.LblType.Location = new System.Drawing.Point(89, 31);
            this.LblType.Name = "LblType";
            this.LblType.Size = new System.Drawing.Size(85, 13);
            this.LblType.TabIndex = 1;
            this.LblType.Text = "Schedule Type :";
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Schedule",
            "Schedule Amendment",
            "Both"});
            this.CmbType.Location = new System.Drawing.Point(177, 29);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(121, 21);
            this.CmbType.TabIndex = 0;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            this.CmbType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbType_KeyDown);
            this.CmbType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbType_KeyPress);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(542, 493);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 458;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.White;
            this.button2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button2.BackgroundImage")));
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.White;
            this.button2.Location = new System.Drawing.Point(438, 493);
            this.button2.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(100, 34);
            this.button2.TabIndex = 457;
            this.button2.Text = "&Submit";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // FrmScheduleApproval
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1077, 539);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.button2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmScheduleApproval";
            this.Tag = "Schedule Approval";
            this.Text = "Supplier Purchase Order Schedule And Schedule Amendment Approval";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmScheduleApproval_FormClosing);
            this.Load += new System.EventHandler(this.FrmScheduleApproval_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxScheduleApproval)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.ComboBox CmbVendor;
        private System.Windows.Forms.Label LblVendor;
        private System.Windows.Forms.Label LblType;
        private System.Windows.Forms.ComboBox CmbType;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxScheduleApproval;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtschNo;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.CheckBox Chkselectall;
        private System.Windows.Forms.TextBox TxtvendorCode;
        private System.Windows.Forms.TextBox TxtvendorName;
        private System.Windows.Forms.Label label3;
    }
}