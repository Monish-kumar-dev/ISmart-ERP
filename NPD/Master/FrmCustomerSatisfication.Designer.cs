namespace SWOT_MFG
{
    partial class FrmCustomerSatisfication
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCustomerSatisfication));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.TxtAccYr = new System.Windows.Forms.TextBox();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.TxtPartName = new System.Windows.Forms.TextBox();
            this.TxtPartNo = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.GrdCustSp = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtEntryDate = new System.Windows.Forms.TextBox();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.txtEntryNo = new System.Windows.Forms.TextBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.tabPage2 = new System.Windows.Forms.TabPage();
            this.GrdEditPotential = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtSEntryNo = new System.Windows.Forms.TextBox();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCustSp)).BeginInit();
            this.tabPage2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditPotential)).BeginInit();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.tabPage2);
            this.tabControl1.Location = new System.Drawing.Point(4, 2);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(651, 397);
            this.tabControl1.TabIndex = 28;
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.Turquoise;
            this.Add.Controls.Add(this.TxtAccYr);
            this.Add.Controls.Add(this.TxtCustName);
            this.Add.Controls.Add(this.TxtPartName);
            this.Add.Controls.Add(this.TxtPartNo);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtLocationName);
            this.Add.Controls.Add(this.TxtLocationCode);
            this.Add.Controls.Add(this.label10);
            this.Add.Controls.Add(this.GrdCustSp);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.TxtEntryDate);
            this.Add.Controls.Add(this.TxtCustCode);
            this.Add.Controls.Add(this.txtEntryNo);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.TxtAccYear);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(643, 371);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // TxtAccYr
            // 
            this.TxtAccYr.BackColor = System.Drawing.Color.White;
            this.TxtAccYr.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYr.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYr.Location = new System.Drawing.Point(203, 34);
            this.TxtAccYr.MaxLength = 15;
            this.TxtAccYr.Name = "TxtAccYr";
            this.TxtAccYr.ReadOnly = true;
            this.TxtAccYr.Size = new System.Drawing.Size(124, 23);
            this.TxtAccYr.TabIndex = 467;
            // 
            // TxtCustName
            // 
            this.TxtCustName.BackColor = System.Drawing.Color.LightGray;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Font = new System.Drawing.Font("Calibri", 9.75F);
            this.TxtCustName.Location = new System.Drawing.Point(202, 89);
            this.TxtCustName.MaxLength = 150;
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.Size = new System.Drawing.Size(207, 23);
            this.TxtCustName.TabIndex = 466;
            // 
            // TxtPartName
            // 
            this.TxtPartName.BackColor = System.Drawing.Color.LightGray;
            this.TxtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartName.Location = new System.Drawing.Point(203, 60);
            this.TxtPartName.MaxLength = 15;
            this.TxtPartName.Name = "TxtPartName";
            this.TxtPartName.ReadOnly = true;
            this.TxtPartName.Size = new System.Drawing.Size(204, 23);
            this.TxtPartName.TabIndex = 452;
            // 
            // TxtPartNo
            // 
            this.TxtPartNo.BackColor = System.Drawing.Color.White;
            this.TxtPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartNo.Location = new System.Drawing.Point(113, 60);
            this.TxtPartNo.MaxLength = 5;
            this.TxtPartNo.Name = "TxtPartNo";
            this.TxtPartNo.ReadOnly = true;
            this.TxtPartNo.Size = new System.Drawing.Size(91, 23);
            this.TxtPartNo.TabIndex = 451;
            this.TxtPartNo.Tag = "S Location";
            this.TxtPartNo.DoubleClick += new System.EventHandler(this.TxtPartNo_DoubleClick);
            this.TxtPartNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartNo_KeyDown);
            this.TxtPartNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartNo_KeyPress);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(43, 63);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(63, 15);
            this.label5.TabIndex = 453;
            this.label5.Text = "PartCode :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(410, 10);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(69, 15);
            this.label2.TabIndex = 450;
            this.label2.Text = "Entry Date :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(7, 91);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(99, 15);
            this.label3.TabIndex = 449;
            this.label3.Text = "Customer Name :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(47, 36);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(59, 15);
            this.label1.TabIndex = 448;
            this.label1.Text = "Entry No :";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(204, 7);
            this.TxtLocationName.MaxLength = 15;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(201, 23);
            this.TxtLocationName.TabIndex = 446;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(113, 7);
            this.TxtLocationCode.MaxLength = 5;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(92, 23);
            this.TxtLocationCode.TabIndex = 445;
            this.TxtLocationCode.Tag = "S Location";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(47, 10);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(59, 15);
            this.label10.TabIndex = 447;
            this.label10.Text = "Location :";
            // 
            // GrdCustSp
            // 
            this.GrdCustSp.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdCustSp.ColumnInfo = resources.GetString("GrdCustSp.ColumnInfo");
            this.GrdCustSp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdCustSp.Location = new System.Drawing.Point(6, 119);
            this.GrdCustSp.Name = "GrdCustSp";
            this.GrdCustSp.Rows.Count = 2;
            this.GrdCustSp.Rows.DefaultSize = 20;
            this.GrdCustSp.Size = new System.Drawing.Size(628, 210);
            this.GrdCustSp.StyleInfo = resources.GetString("GrdCustSp.StyleInfo");
            this.GrdCustSp.TabIndex = 444;
            this.GrdCustSp.TabStop = false;
            this.GrdCustSp.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdCustSp_KeyDown);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Calibri", 9.75F);
            this.DTP1.Location = new System.Drawing.Point(568, 8);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 23);
            this.DTP1.TabIndex = 37;
            // 
            // TxtEntryDate
            // 
            this.TxtEntryDate.BackColor = System.Drawing.Color.White;
            this.TxtEntryDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtEntryDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtEntryDate.Location = new System.Drawing.Point(482, 8);
            this.TxtEntryDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtEntryDate.MaxLength = 15;
            this.TxtEntryDate.Name = "TxtEntryDate";
            this.TxtEntryDate.ReadOnly = true;
            this.TxtEntryDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtEntryDate.Size = new System.Drawing.Size(105, 23);
            this.TxtEntryDate.TabIndex = 36;
            this.TxtEntryDate.Tag = "D Entry Date";
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.BackColor = System.Drawing.Color.White;
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCustCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustCode.Location = new System.Drawing.Point(113, 89);
            this.TxtCustCode.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtCustCode.MaxLength = 20;
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.ReadOnly = true;
            this.TxtCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustCode.Size = new System.Drawing.Size(91, 23);
            this.TxtCustCode.TabIndex = 35;
            this.TxtCustCode.Tag = "";
            // 
            // txtEntryNo
            // 
            this.txtEntryNo.BackColor = System.Drawing.Color.White;
            this.txtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtEntryNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtEntryNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtEntryNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtEntryNo.Location = new System.Drawing.Point(113, 34);
            this.txtEntryNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtEntryNo.MaxLength = 20;
            this.txtEntryNo.Name = "txtEntryNo";
            this.txtEntryNo.ReadOnly = true;
            this.txtEntryNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtEntryNo.Size = new System.Drawing.Size(92, 23);
            this.txtEntryNo.TabIndex = 34;
            this.txtEntryNo.Tag = "S Customer Code";
            this.txtEntryNo.TextChanged += new System.EventHandler(this.txtEntryNo_TextChanged);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(330, 332);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 33;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(224, 332);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 32;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.White;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.Location = new System.Drawing.Point(244, 7);
            this.TxtAccYear.MaxLength = 5;
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.Size = new System.Drawing.Size(91, 23);
            this.TxtAccYear.TabIndex = 454;
            this.TxtAccYear.Tag = "S Location";
            // 
            // tabPage2
            // 
            this.tabPage2.BackColor = System.Drawing.Color.Turquoise;
            this.tabPage2.Controls.Add(this.GrdEditPotential);
            this.tabPage2.Controls.Add(this.label4);
            this.tabPage2.Controls.Add(this.TxtSEntryNo);
            this.tabPage2.Location = new System.Drawing.Point(4, 22);
            this.tabPage2.Name = "tabPage2";
            this.tabPage2.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage2.Size = new System.Drawing.Size(643, 371);
            this.tabPage2.TabIndex = 1;
            this.tabPage2.Text = "Edit";
            // 
            // GrdEditPotential
            // 
            this.GrdEditPotential.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdEditPotential.ColumnInfo = resources.GetString("GrdEditPotential.ColumnInfo");
            this.GrdEditPotential.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdEditPotential.Location = new System.Drawing.Point(19, 54);
            this.GrdEditPotential.Name = "GrdEditPotential";
            this.GrdEditPotential.Rows.Count = 2;
            this.GrdEditPotential.Rows.DefaultSize = 20;
            this.GrdEditPotential.Size = new System.Drawing.Size(604, 295);
            this.GrdEditPotential.StyleInfo = resources.GetString("GrdEditPotential.StyleInfo");
            this.GrdEditPotential.TabIndex = 455;
            this.GrdEditPotential.TabStop = false;
            this.GrdEditPotential.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdEditPotential_MouseClick);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(92, 19);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(59, 15);
            this.label4.TabIndex = 450;
            this.label4.Text = "Entry No :";
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BackColor = System.Drawing.Color.White;
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSEntryNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSEntryNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSEntryNo.Location = new System.Drawing.Point(155, 17);
            this.TxtSEntryNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtSEntryNo.MaxLength = 20;
            this.TxtSEntryNo.Name = "TxtSEntryNo";
            this.TxtSEntryNo.ReadOnly = true;
            this.TxtSEntryNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSEntryNo.Size = new System.Drawing.Size(194, 23);
            this.TxtSEntryNo.TabIndex = 449;
            this.TxtSEntryNo.Tag = "S Customer Code";
            // 
            // FrmCustomerSatisfication
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(653, 407);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmCustomerSatisfication";
            this.Text = "Customer Satisfication";
            this.Load += new System.EventHandler(this.FrmCustomerSatisfication_Load);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCustSp)).EndInit();
            this.tabPage2.ResumeLayout(false);
            this.tabPage2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditPotential)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.DateTimePicker DTP1;
        public System.Windows.Forms.TextBox TxtEntryDate;
        public System.Windows.Forms.TextBox TxtCustCode;
        public System.Windows.Forms.TextBox txtEntryNo;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TabPage tabPage2;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdCustSp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label4;
        public System.Windows.Forms.TextBox TxtSEntryNo;
        private System.Windows.Forms.TextBox TxtPartName;
        private System.Windows.Forms.TextBox TxtPartNo;
        private System.Windows.Forms.Label label5;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdEditPotential;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.TextBox TxtAccYr;


    }
}