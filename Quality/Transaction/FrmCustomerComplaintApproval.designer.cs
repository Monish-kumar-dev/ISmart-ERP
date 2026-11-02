namespace SWOT_MFG
{
    partial class FrmCustomerComplaintApproval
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCustomerComplaintApproval));
            this.CboType = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.GridPO = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtvendorCode = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtPoNo = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.GridPO)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // CboType
            // 
            this.CboType.FormattingEnabled = true;
            this.CboType.Location = new System.Drawing.Point(16, 14);
            this.CboType.Name = "CboType";
            this.CboType.Size = new System.Drawing.Size(67, 21);
            this.CboType.TabIndex = 441;
            this.CboType.Visible = false;
            this.CboType.SelectedIndexChanged += new System.EventHandler(this.CboType_SelectedIndexChanged);
            this.CboType.Enter += new System.EventHandler(this.CboType_Enter);
            this.CboType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CboType_KeyDown);
            this.CboType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CboType_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(13, 20);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(39, 15);
            this.label1.TabIndex = 440;
            this.label1.Text = "Type :";
            this.label1.Visible = false;
            // 
            // GridPO
            // 
            this.GridPO.ColumnInfo = resources.GetString("GridPO.ColumnInfo");
            this.GridPO.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridPO.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridPO.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridPO.Location = new System.Drawing.Point(6, 47);
            this.GridPO.Name = "GridPO";
            this.GridPO.Rows.Count = 2;
            this.GridPO.Rows.DefaultSize = 20;
            this.GridPO.Size = new System.Drawing.Size(1106, 407);
            this.GridPO.StyleInfo = resources.GetString("GridPO.StyleInfo");
            this.GridPO.TabIndex = 439;
            this.GridPO.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GridPO_MouseClick);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.button1);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.TxtvendorCode);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.TxtPoNo);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.GridPO);
            this.groupBox1.Controls.Add(this.CboType);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Location = new System.Drawing.Point(0, -4);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1131, 468);
            this.groupBox1.TabIndex = 442;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // TxtvendorCode
            // 
            this.TxtvendorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtvendorCode.Location = new System.Drawing.Point(556, 23);
            this.TxtvendorCode.Name = "TxtvendorCode";
            this.TxtvendorCode.ReadOnly = true;
            this.TxtvendorCode.Size = new System.Drawing.Size(237, 20);
            this.TxtvendorCode.TabIndex = 446;
            this.TxtvendorCode.DoubleClick += new System.EventHandler(this.TxtvendorCode_DoubleClick);
            this.TxtvendorCode.Enter += new System.EventHandler(this.TxtvendorCode_Enter);
            this.TxtvendorCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtvendorCode_KeyDown);
            this.TxtvendorCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtvendorCode_KeyPress);
            this.TxtvendorCode.Leave += new System.EventHandler(this.TxtvendorCode_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(503, 25);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(50, 15);
            this.label3.TabIndex = 444;
            this.label3.Text = "Wo No :";
            // 
            // TxtPoNo
            // 
            this.TxtPoNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPoNo.Location = new System.Drawing.Point(193, 21);
            this.TxtPoNo.Name = "TxtPoNo";
            this.TxtPoNo.ReadOnly = true;
            this.TxtPoNo.Size = new System.Drawing.Size(205, 20);
            this.TxtPoNo.TabIndex = 443;
            this.TxtPoNo.TextChanged += new System.EventHandler(this.TxtPoNo_TextChanged);
            this.TxtPoNo.DoubleClick += new System.EventHandler(this.TxtPoNo_DoubleClick);
            this.TxtPoNo.Enter += new System.EventHandler(this.TxtPoNo_Enter);
            this.TxtPoNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPoNo_KeyDown);
            this.TxtPoNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPoNo_KeyPress);
            this.TxtPoNo.Leave += new System.EventHandler(this.TxtPoNo_Leave);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(126, 23);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(62, 15);
            this.label2.TabIndex = 442;
            this.label2.Text = "Entry No  :";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(1030, 15);
            this.button1.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 448;
            this.button1.Text = "&Refresh";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(947, 15);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 447;
            this.BtnSubmit.Text = "&Process";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // FrmCustomerComplaintApproval
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1130, 463);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmCustomerComplaintApproval";
            this.Tag = "Customer Complaint Approval";
            this.Text = "Customer Complaint Approval";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmPurchaseOrderApproval_FormClosing);
            this.Load += new System.EventHandler(this.FrmPurchaseOrderApproval_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GridPO)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.ComboBox CboType;
        private System.Windows.Forms.Label label1;
        private C1.Win.C1FlexGrid.C1FlexGrid GridPO;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtPoNo;
        private System.Windows.Forms.TextBox TxtvendorCode;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button button1;
    }
}