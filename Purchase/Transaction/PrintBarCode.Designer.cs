namespace SWOT_MFG
{
    partial class PrintBarCode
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(PrintBarCode));
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.TxtGrnNo = new System.Windows.Forms.TextBox();
            this.LblS5 = new System.Windows.Forms.Label();
            this.LblGrnDate = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtGrnDate = new System.Windows.Forms.TextBox();
            this.LblGrnNo = new System.Windows.Forms.Label();
            this.LblLOT = new System.Windows.Forms.Label();
            this.TxtLot = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.txtItemcode = new System.Windows.Forms.TextBox();
            this.txtItemName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.txtItemQty = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.grpgrn = new System.Windows.Forms.GroupBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.CmbScreen = new System.Windows.Forms.ComboBox();
            this.label7 = new System.Windows.Forms.Label();
            this.grpgrn.SuspendLayout();
            this.SuspendLayout();
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(297, 180);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(90, 32);
            this.BtnCancel.TabIndex = 68;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.Color.White;
            this.BtnPrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrint.BackgroundImage")));
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.White;
            this.BtnPrint.Location = new System.Drawing.Point(206, 180);
            this.BtnPrint.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(90, 32);
            this.BtnPrint.TabIndex = 67;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // TxtGrnNo
            // 
            this.TxtGrnNo.AcceptsReturn = true;
            this.TxtGrnNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtGrnNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGrnNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtGrnNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGrnNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtGrnNo.Location = new System.Drawing.Point(79, 19);
            this.TxtGrnNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtGrnNo.MaximumSize = new System.Drawing.Size(300, 26);
            this.TxtGrnNo.MaxLength = 100;
            this.TxtGrnNo.Name = "TxtGrnNo";
            this.TxtGrnNo.ReadOnly = true;
            this.TxtGrnNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtGrnNo.Size = new System.Drawing.Size(211, 23);
            this.TxtGrnNo.TabIndex = 39;
            this.TxtGrnNo.Tag = "S Goods Receipt No";
            this.TxtGrnNo.TextChanged += new System.EventHandler(this.TxtGrnNo_TextChanged);
            this.TxtGrnNo.DoubleClick += new System.EventHandler(this.TxtGrnNo_DoubleClick);
            this.TxtGrnNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtGrnNo_KeyDown);
            this.TxtGrnNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGrnNo_KeyPress);
            // 
            // LblS5
            // 
            this.LblS5.AutoSize = true;
            this.LblS5.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS5.ForeColor = System.Drawing.Color.Blue;
            this.LblS5.Location = new System.Drawing.Point(553, 21);
            this.LblS5.Name = "LblS5";
            this.LblS5.Size = new System.Drawing.Size(13, 15);
            this.LblS5.TabIndex = 52;
            this.LblS5.Text = "*";
            // 
            // LblGrnDate
            // 
            this.LblGrnDate.AutoSize = true;
            this.LblGrnDate.BackColor = System.Drawing.Color.Transparent;
            this.LblGrnDate.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblGrnDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGrnDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblGrnDate.Location = new System.Drawing.Point(377, 21);
            this.LblGrnDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblGrnDate.Name = "LblGrnDate";
            this.LblGrnDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblGrnDate.Size = new System.Drawing.Size(67, 15);
            this.LblGrnDate.TabIndex = 51;
            this.LblGrnDate.Text = "GRN Date  :";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(297, 24);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(13, 15);
            this.LblS1.TabIndex = 42;
            this.LblS1.Text = "*";
            // 
            // TxtGrnDate
            // 
            this.TxtGrnDate.AcceptsReturn = true;
            this.TxtGrnDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtGrnDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGrnDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtGrnDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGrnDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtGrnDate.Location = new System.Drawing.Point(446, 19);
            this.TxtGrnDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtGrnDate.MaximumSize = new System.Drawing.Size(110, 22);
            this.TxtGrnDate.MaxLength = 100;
            this.TxtGrnDate.Name = "TxtGrnDate";
            this.TxtGrnDate.ReadOnly = true;
            this.TxtGrnDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtGrnDate.Size = new System.Drawing.Size(100, 23);
            this.TxtGrnDate.TabIndex = 49;
            this.TxtGrnDate.Tag = "D GRN Date";
            // 
            // LblGrnNo
            // 
            this.LblGrnNo.AutoSize = true;
            this.LblGrnNo.BackColor = System.Drawing.Color.Transparent;
            this.LblGrnNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblGrnNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGrnNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblGrnNo.Location = new System.Drawing.Point(15, 23);
            this.LblGrnNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblGrnNo.Name = "LblGrnNo";
            this.LblGrnNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblGrnNo.Size = new System.Drawing.Size(57, 15);
            this.LblGrnNo.TabIndex = 41;
            this.LblGrnNo.Text = "GRN No  :";
            // 
            // LblLOT
            // 
            this.LblLOT.AutoSize = true;
            this.LblLOT.BackColor = System.Drawing.Color.Transparent;
            this.LblLOT.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLOT.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLOT.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblLOT.Location = new System.Drawing.Point(17, 87);
            this.LblLOT.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLOT.Name = "LblLOT";
            this.LblLOT.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLOT.Size = new System.Drawing.Size(54, 15);
            this.LblLOT.TabIndex = 55;
            this.LblLOT.Tag = "S Supplier Code";
            this.LblLOT.Text = "LOT No  :";
            // 
            // TxtLot
            // 
            this.TxtLot.AcceptsReturn = true;
            this.TxtLot.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLot.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLot.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLot.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLot.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLot.Location = new System.Drawing.Point(79, 85);
            this.TxtLot.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtLot.MaximumSize = new System.Drawing.Size(210, 26);
            this.TxtLot.MaxLength = 100;
            this.TxtLot.Name = "TxtLot";
            this.TxtLot.ReadOnly = true;
            this.TxtLot.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLot.Size = new System.Drawing.Size(178, 23);
            this.TxtLot.TabIndex = 54;
            this.TxtLot.Tag = "S Supplier Code";
            this.TxtLot.DoubleClick += new System.EventHandler(this.TxtLot_DoubleClick);
            this.TxtLot.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLot_KeyDown);
            this.TxtLot.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLot_KeyPress);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(309, 23);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(53, 15);
            this.label8.TabIndex = 59;
            this.label8.Text = "Press F1";
            // 
            // txtItemcode
            // 
            this.txtItemcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtItemcode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtItemcode.Location = new System.Drawing.Point(79, 50);
            this.txtItemcode.Name = "txtItemcode";
            this.txtItemcode.ReadOnly = true;
            this.txtItemcode.Size = new System.Drawing.Size(100, 23);
            this.txtItemcode.TabIndex = 60;
            this.txtItemcode.DoubleClick += new System.EventHandler(this.txtItemcode_DoubleClick);
            this.txtItemcode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtItemcode_KeyDown);
            this.txtItemcode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtItemcode_KeyPress);
            // 
            // txtItemName
            // 
            this.txtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtItemName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtItemName.Location = new System.Drawing.Point(176, 50);
            this.txtItemName.Name = "txtItemName";
            this.txtItemName.ReadOnly = true;
            this.txtItemName.Size = new System.Drawing.Size(239, 23);
            this.txtItemName.TabIndex = 61;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(4, 54);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(67, 15);
            this.label3.TabIndex = 63;
            this.label3.Text = "Item Code :";
            // 
            // txtItemQty
            // 
            this.txtItemQty.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtItemQty.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtItemQty.Location = new System.Drawing.Point(446, 85);
            this.txtItemQty.Name = "txtItemQty";
            this.txtItemQty.ReadOnly = true;
            this.txtItemQty.Size = new System.Drawing.Size(75, 23);
            this.txtItemQty.TabIndex = 4;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(386, 88);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(60, 15);
            this.label4.TabIndex = 5;
            this.label4.Text = "Quantity :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(420, 55);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(13, 15);
            this.label2.TabIndex = 64;
            this.label2.Text = "*";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(432, 54);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(53, 15);
            this.label1.TabIndex = 65;
            this.label1.Text = "Press F1";
            // 
            // grpgrn
            // 
            this.grpgrn.Controls.Add(this.label5);
            this.grpgrn.Controls.Add(this.label6);
            this.grpgrn.Controls.Add(this.label1);
            this.grpgrn.Controls.Add(this.label2);
            this.grpgrn.Controls.Add(this.label4);
            this.grpgrn.Controls.Add(this.txtItemQty);
            this.grpgrn.Controls.Add(this.label3);
            this.grpgrn.Controls.Add(this.txtItemName);
            this.grpgrn.Controls.Add(this.txtItemcode);
            this.grpgrn.Controls.Add(this.label8);
            this.grpgrn.Controls.Add(this.TxtLot);
            this.grpgrn.Controls.Add(this.LblLOT);
            this.grpgrn.Controls.Add(this.LblGrnNo);
            this.grpgrn.Controls.Add(this.TxtGrnDate);
            this.grpgrn.Controls.Add(this.LblS1);
            this.grpgrn.Controls.Add(this.LblGrnDate);
            this.grpgrn.Controls.Add(this.LblS5);
            this.grpgrn.Controls.Add(this.TxtGrnNo);
            this.grpgrn.Location = new System.Drawing.Point(9, 40);
            this.grpgrn.Name = "grpgrn";
            this.grpgrn.Size = new System.Drawing.Size(576, 130);
            this.grpgrn.TabIndex = 69;
            this.grpgrn.TabStop = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(276, 87);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(53, 15);
            this.label5.TabIndex = 67;
            this.label5.Text = "Press F1";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(264, 88);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(13, 15);
            this.label6.TabIndex = 66;
            this.label6.Text = "*";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(450, 187);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(125, 18);
            this.LblMandatory.TabIndex = 70;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // CmbScreen
            // 
            this.CmbScreen.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbScreen.FormattingEnabled = true;
            this.CmbScreen.Items.AddRange(new object[] {
            "SupplierGRN",
            "RMConversion",
            "ProductionEntry",
            "ItemOpening",
            "OpenJobCard"});
            this.CmbScreen.Location = new System.Drawing.Point(275, 13);
            this.CmbScreen.Name = "CmbScreen";
            this.CmbScreen.Size = new System.Drawing.Size(121, 21);
            this.CmbScreen.TabIndex = 71;
            this.CmbScreen.SelectedIndexChanged += new System.EventHandler(this.CmbScreen_SelectedIndexChanged);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(197, 16);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(78, 13);
            this.label7.TabIndex = 72;
            this.label7.Text = "Screen Name :";
            // 
            // PrintBarCode
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(593, 222);
            this.Controls.Add(this.label7);
            this.Controls.Add(this.CmbScreen);
            this.Controls.Add(this.LblMandatory);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.grpgrn);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "PrintBarCode";
            this.Text = "Print BarCode";
            this.Load += new System.EventHandler(this.PrintBarCode_Load);
            this.grpgrn.ResumeLayout(false);
            this.grpgrn.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnPrint;
        public System.Windows.Forms.TextBox TxtGrnNo;
        private System.Windows.Forms.Label LblS5;
        public System.Windows.Forms.Label LblGrnDate;
        private System.Windows.Forms.Label LblS1;
        public System.Windows.Forms.TextBox TxtGrnDate;
        public System.Windows.Forms.Label LblGrnNo;
        public System.Windows.Forms.Label LblLOT;
        public System.Windows.Forms.TextBox TxtLot;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox txtItemcode;
        private System.Windows.Forms.TextBox txtItemName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox txtItemQty;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.GroupBox grpgrn;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.ComboBox CmbScreen;
        private System.Windows.Forms.Label label7;
    }
}