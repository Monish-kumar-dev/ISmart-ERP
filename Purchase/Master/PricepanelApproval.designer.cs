namespace SWOT_MFG
{
    partial class PricepanelApproval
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(PricepanelApproval));
            this.ChkSlAccQty = new System.Windows.Forms.CheckBox();
            this.ChkAppItem = new System.Windows.Forms.CheckBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GridPricePanelApproval = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtvendorCode = new System.Windows.Forms.TextBox();
            this.TxtvendorName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GridPricePanelApproval)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // ChkSlAccQty
            // 
            this.ChkSlAccQty.AutoSize = true;
            this.ChkSlAccQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkSlAccQty.ForeColor = System.Drawing.Color.Black;
            this.ChkSlAccQty.Location = new System.Drawing.Point(723, 26);
            this.ChkSlAccQty.Name = "ChkSlAccQty";
            this.ChkSlAccQty.Size = new System.Drawing.Size(86, 19);
            this.ChkSlAccQty.TabIndex = 1;
            this.ChkSlAccQty.Text = "Select All";
            this.ChkSlAccQty.UseVisualStyleBackColor = true;
            this.ChkSlAccQty.CheckedChanged += new System.EventHandler(this.ChkSlAccQty_CheckedChanged);
            // 
            // ChkAppItem
            // 
            this.ChkAppItem.AutoSize = true;
            this.ChkAppItem.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkAppItem.Location = new System.Drawing.Point(849, 26);
            this.ChkAppItem.Name = "ChkAppItem";
            this.ChkAppItem.Size = new System.Drawing.Size(141, 19);
            this.ChkAppItem.TabIndex = 2;
            this.ChkAppItem.Text = "Approved Vendors";
            this.ChkAppItem.UseVisualStyleBackColor = false;
            this.ChkAppItem.CheckedChanged += new System.EventHandler(this.ChkAppItem_CheckedChanged);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(573, 441);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 5;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GridPricePanelApproval
            // 
            this.GridPricePanelApproval.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GridPricePanelApproval.ColumnInfo = resources.GetString("GridPricePanelApproval.ColumnInfo");
            this.GridPricePanelApproval.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridPricePanelApproval.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridPricePanelApproval.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridPricePanelApproval.Location = new System.Drawing.Point(6, 57);
            this.GridPricePanelApproval.Name = "GridPricePanelApproval";
            this.GridPricePanelApproval.Rows.Count = 2;
            this.GridPricePanelApproval.Rows.DefaultSize = 20;
            this.GridPricePanelApproval.Size = new System.Drawing.Size(1129, 374);
            this.GridPricePanelApproval.StyleInfo = resources.GetString("GridPricePanelApproval.StyleInfo");
            this.GridPricePanelApproval.TabIndex = 3;
            this.GridPricePanelApproval.TabStop = false;
            this.GridPricePanelApproval.Click += new System.EventHandler(this.GridPricePanelApproval_Click);
            this.GridPricePanelApproval.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GridPricePanelApproval_MouseClick);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(495, 441);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 4;
            this.BtnSubmit.Text = "&Approve";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtvendorCode);
            this.groupBox1.Controls.Add(this.TxtvendorName);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.GridPricePanelApproval);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.ChkSlAccQty);
            this.groupBox1.Controls.Add(this.ChkAppItem);
            this.groupBox1.Location = new System.Drawing.Point(2, 2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1150, 478);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.White;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(1031, 22);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 656;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(500, 25);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(55, 15);
            this.label1.TabIndex = 655;
            this.label1.Text = "Press F1";
            // 
            // TxtvendorCode
            // 
            this.TxtvendorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtvendorCode.Location = new System.Drawing.Point(207, 22);
            this.TxtvendorCode.Name = "TxtvendorCode";
            this.TxtvendorCode.ReadOnly = true;
            this.TxtvendorCode.Size = new System.Drawing.Size(78, 21);
            this.TxtvendorCode.TabIndex = 654;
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
            this.TxtvendorName.Location = new System.Drawing.Point(284, 22);
            this.TxtvendorName.Name = "TxtvendorName";
            this.TxtvendorName.ReadOnly = true;
            this.TxtvendorName.Size = new System.Drawing.Size(210, 21);
            this.TxtvendorName.TabIndex = 653;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(102, 25);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(96, 15);
            this.label3.TabIndex = 652;
            this.label3.Text = "Supplier Name :";
            // 
            // PricepanelApproval
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1159, 485);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "PricepanelApproval";
            this.Text = "Price Panel Approval";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.PricepanelApproval_FormClosing);
            this.Load += new System.EventHandler(this.PricepanelApproval_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.PricepanelApproval_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GridPricePanelApproval)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.CheckBox ChkSlAccQty;
        private System.Windows.Forms.CheckBox ChkAppItem;
        private System.Windows.Forms.Button BtnCancel;
        private C1.Win.C1FlexGrid.C1FlexGrid GridPricePanelApproval;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtvendorCode;
        private System.Windows.Forms.TextBox TxtvendorName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button BtnRefresh;
    }
}