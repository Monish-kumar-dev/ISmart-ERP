namespace SWOT_MFG
{
    partial class FrmBillType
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBillType));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label4 = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.TxtBillType = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtEntryno = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.TxtsEntryNo = new System.Windows.Forms.TextBox();
            this.GrdType = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label3 = new System.Windows.Forms.Label();
            this.CmbPurBillType = new System.Windows.Forms.ComboBox();
            this.LblPurchType = new System.Windows.Forms.Label();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.CmbPurBillType);
            this.groupBox1.Controls.Add(this.LblPurchType);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.LblS2);
            this.groupBox1.Controls.Add(this.LblMandatory);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.TxtBillType);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtEntryno);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(559, 117);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Add";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(288, 27);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 443;
            this.label4.Text = "*";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(218, 26);
            this.LblS2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 444;
            this.LblS2.Text = "*";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(445, 78);
            this.LblMandatory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 443;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(174, 80);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 56;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(282, 80);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 57;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TxtBillType
            // 
            this.TxtBillType.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtBillType.Location = new System.Drawing.Point(302, 24);
            this.TxtBillType.Name = "TxtBillType";
            this.TxtBillType.Size = new System.Drawing.Size(251, 20);
            this.TxtBillType.TabIndex = 3;
            this.TxtBillType.Tag = "S Bill Type";
            this.TxtBillType.TextChanged += new System.EventHandler(this.TxtBillType_TextChanged);
            this.TxtBillType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtBillType_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(230, 24);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(59, 15);
            this.label2.TabIndex = 2;
            this.label2.Text = "Bill Type :";
            // 
            // TxtEntryno
            // 
            this.TxtEntryno.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryno.Location = new System.Drawing.Point(75, 23);
            this.TxtEntryno.Name = "TxtEntryno";
            this.TxtEntryno.ReadOnly = true;
            this.TxtEntryno.Size = new System.Drawing.Size(141, 20);
            this.TxtEntryno.TabIndex = 1;
            this.TxtEntryno.Tag = "S Entry No";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(12, 23);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(59, 15);
            this.label1.TabIndex = 0;
            this.label1.Text = "Entry No :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.LblHelp);
            this.groupBox2.Controls.Add(this.TxtsEntryNo);
            this.groupBox2.Controls.Add(this.GrdType);
            this.groupBox2.Controls.Add(this.label3);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 117);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(559, 223);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            this.groupBox2.Tag = "";
            this.groupBox2.Text = "Edit";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(387, 16);
            this.LblHelp.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 442;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // TxtsEntryNo
            // 
            this.TxtsEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsEntryNo.Location = new System.Drawing.Point(239, 13);
            this.TxtsEntryNo.Name = "TxtsEntryNo";
            this.TxtsEntryNo.Size = new System.Drawing.Size(141, 20);
            this.TxtsEntryNo.TabIndex = 59;
            this.TxtsEntryNo.TextChanged += new System.EventHandler(this.TxtsEntryNo_TextChanged);
            this.TxtsEntryNo.DoubleClick += new System.EventHandler(this.TxtsEntryNo_DoubleClick);
            this.TxtsEntryNo.Enter += new System.EventHandler(this.TxtsEntryNo_Enter);
            this.TxtsEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtsEntryNo_KeyDown);
            this.TxtsEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtsEntryNo_KeyPress);
            this.TxtsEntryNo.Leave += new System.EventHandler(this.TxtsEntryNo_Leave);
            // 
            // GrdType
            // 
            this.GrdType.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdType.ColumnInfo = resources.GetString("GrdType.ColumnInfo");
            this.GrdType.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdType.Location = new System.Drawing.Point(3, 38);
            this.GrdType.Name = "GrdType";
            this.GrdType.Rows.Count = 2;
            this.GrdType.Rows.DefaultSize = 20;
            this.GrdType.Size = new System.Drawing.Size(552, 180);
            this.GrdType.TabIndex = 441;
            this.GrdType.TabStop = false;
            this.GrdType.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdType_MouseClick);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(177, 14);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(59, 15);
            this.label3.TabIndex = 58;
            this.label3.Text = "Entry No :";
            // 
            // CmbPurBillType
            // 
            this.CmbPurBillType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbPurBillType.FormattingEnabled = true;
            this.CmbPurBillType.Items.AddRange(new object[] {
            "Manufacturing",
            "Dealer",
            "Labour Bill",
            "Service Provider",
            "Supplier",
            "Expense"});
            this.CmbPurBillType.Location = new System.Drawing.Point(302, 50);
            this.CmbPurBillType.Name = "CmbPurBillType";
            this.CmbPurBillType.Size = new System.Drawing.Size(110, 23);
            this.CmbPurBillType.TabIndex = 445;
            this.CmbPurBillType.Tag = "S Purchase Bill Type";
            // 
            // LblPurchType
            // 
            this.LblPurchType.AutoSize = true;
            this.LblPurchType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPurchType.Location = new System.Drawing.Point(175, 53);
            this.LblPurchType.Name = "LblPurchType";
            this.LblPurchType.Size = new System.Drawing.Size(114, 15);
            this.LblPurchType.TabIndex = 446;
            this.LblPurchType.Text = "Purchase Bill Type :";
            // 
            // FrmBillType
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(559, 340);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmBillType";
            this.Tag = "Bill Type";
            this.Text = "Bill Type";
            this.Load += new System.EventHandler(this.FrmBillType_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtBillType;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtEntryno;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdType;
        private System.Windows.Forms.TextBox TxtsEntryNo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.ComboBox CmbPurBillType;
        private System.Windows.Forms.Label LblPurchType;
    }
}