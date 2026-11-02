namespace SWOT_MFG
{
    partial class ShearingLayoutApproval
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(ShearingLayoutApproval));
            this.ChkAppItem = new System.Windows.Forms.CheckBox();
            this.LblMand = new System.Windows.Forms.Label();
            this.GrpBox2 = new System.Windows.Forms.GroupBox();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.TxtvendorCode = new System.Windows.Forms.TextBox();
            this.TxtvendorName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.GridVendorApproval = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.ChkSlAccQty = new System.Windows.Forms.CheckBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.GrpBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridVendorApproval)).BeginInit();
            this.SuspendLayout();
            // 
            // ChkAppItem
            // 
            this.ChkAppItem.AutoSize = true;
            this.ChkAppItem.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkAppItem.Location = new System.Drawing.Point(645, 28);
            this.ChkAppItem.Name = "ChkAppItem";
            this.ChkAppItem.Size = new System.Drawing.Size(138, 19);
            this.ChkAppItem.TabIndex = 2;
            this.ChkAppItem.Text = "Approved Layouts";
            this.ChkAppItem.UseVisualStyleBackColor = false;
            this.ChkAppItem.CheckedChanged += new System.EventHandler(this.ChkAppItem_CheckedChanged);
            // 
            // LblMand
            // 
            this.LblMand.AutoSize = true;
            this.LblMand.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMand.ForeColor = System.Drawing.Color.Blue;
            this.LblMand.Location = new System.Drawing.Point(844, 291);
            this.LblMand.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblMand.Name = "LblMand";
            this.LblMand.Size = new System.Drawing.Size(121, 16);
            this.LblMand.TabIndex = 46;
            this.LblMand.Text = " Mandatory Fields";
            this.LblMand.Visible = false;
            // 
            // GrpBox2
            // 
            this.GrpBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.GrpBox2.Controls.Add(this.label1);
            this.GrpBox2.Controls.Add(this.BtnRefresh);
            this.GrpBox2.Controls.Add(this.TxtvendorCode);
            this.GrpBox2.Controls.Add(this.TxtvendorName);
            this.GrpBox2.Controls.Add(this.label3);
            this.GrpBox2.Controls.Add(this.GridVendorApproval);
            this.GrpBox2.Controls.Add(this.ChkSlAccQty);
            this.GrpBox2.Controls.Add(this.BtnCancel);
            this.GrpBox2.Controls.Add(this.BtnSubmit);
            this.GrpBox2.Controls.Add(this.ChkAppItem);
            this.GrpBox2.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.GrpBox2.Location = new System.Drawing.Point(3, -1);
            this.GrpBox2.Name = "GrpBox2";
            this.GrpBox2.Size = new System.Drawing.Size(1112, 530);
            this.GrpBox2.TabIndex = 0;
            this.GrpBox2.TabStop = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(363, 32);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(55, 15);
            this.label1.TabIndex = 651;
            this.label1.Text = "Press F1";
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.White;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(864, 23);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 650;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // TxtvendorCode
            // 
            this.TxtvendorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtvendorCode.Location = new System.Drawing.Point(105, 29);
            this.TxtvendorCode.Name = "TxtvendorCode";
            this.TxtvendorCode.ReadOnly = true;
            this.TxtvendorCode.Size = new System.Drawing.Size(78, 21);
            this.TxtvendorCode.TabIndex = 449;
            this.TxtvendorCode.TextChanged += new System.EventHandler(this.TxtvendorCode_TextChanged);
            this.TxtvendorCode.DoubleClick += new System.EventHandler(this.TxtvendorCode_DoubleClick);
            this.TxtvendorCode.Enter += new System.EventHandler(this.TxtvendorCode_Enter);
            this.TxtvendorCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtvendorCode_KeyDown);
            this.TxtvendorCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtvendorCode_KeyPress);
            this.TxtvendorCode.Leave += new System.EventHandler(this.TxtvendorCode_Leave);
            // 
            // TxtvendorName
            // 
            this.TxtvendorName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtvendorName.Location = new System.Drawing.Point(182, 29);
            this.TxtvendorName.Name = "TxtvendorName";
            this.TxtvendorName.ReadOnly = true;
            this.TxtvendorName.Size = new System.Drawing.Size(179, 21);
            this.TxtvendorName.TabIndex = 448;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(35, 32);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(68, 15);
            this.label3.TabIndex = 447;
            this.label3.Text = "Layout No :";
            // 
            // GridVendorApproval
            // 
            this.GridVendorApproval.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GridVendorApproval.ColumnInfo = resources.GetString("GridVendorApproval.ColumnInfo");
            this.GridVendorApproval.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridVendorApproval.Location = new System.Drawing.Point(10, 64);
            this.GridVendorApproval.Name = "GridVendorApproval";
            this.GridVendorApproval.Rows.Count = 2;
            this.GridVendorApproval.Rows.DefaultSize = 20;
            this.GridVendorApproval.Size = new System.Drawing.Size(1093, 327);
            this.GridVendorApproval.StyleInfo = resources.GetString("GridVendorApproval.StyleInfo");
            this.GridVendorApproval.TabIndex = 3;
            this.GridVendorApproval.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GridVendorApproval_MouseClick);
            // 
            // ChkSlAccQty
            // 
            this.ChkSlAccQty.AutoSize = true;
            this.ChkSlAccQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkSlAccQty.ForeColor = System.Drawing.Color.Black;
            this.ChkSlAccQty.Location = new System.Drawing.Point(481, 28);
            this.ChkSlAccQty.Name = "ChkSlAccQty";
            this.ChkSlAccQty.Size = new System.Drawing.Size(86, 19);
            this.ChkSlAccQty.TabIndex = 1;
            this.ChkSlAccQty.Text = "Select All";
            this.ChkSlAccQty.UseVisualStyleBackColor = false;
            this.ChkSlAccQty.CheckedChanged += new System.EventHandler(this.ChkSlAccQty_CheckedChanged);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(557, 491);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 5;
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
            this.BtnSubmit.Location = new System.Drawing.Point(481, 491);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 4;
            this.BtnSubmit.Text = "&Approve";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // ShearingLayoutApproval
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1117, 528);
            this.Controls.Add(this.GrpBox2);
            this.Controls.Add(this.LblMand);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "ShearingLayoutApproval";
            this.SizeGripStyle = System.Windows.Forms.SizeGripStyle.Show;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Shearing Layout Approval";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmVendorApproval_FormClosing);
            this.Load += new System.EventHandler(this.FrmVendorApproval_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmVendorApproval_KeyPress);
            this.GrpBox2.ResumeLayout(false);
            this.GrpBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridVendorApproval)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.CheckBox ChkAppItem;
        private System.Windows.Forms.Label LblMand;
        private System.Windows.Forms.GroupBox GrpBox2;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.CheckBox ChkSlAccQty;
        private C1.Win.C1FlexGrid.C1FlexGrid GridVendorApproval;
        private System.Windows.Forms.TextBox TxtvendorCode;
        private System.Windows.Forms.TextBox TxtvendorName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Label label1;
    }
}