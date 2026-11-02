namespace SWOT_MFG
{
    partial class FrmEmployeeOperationMapping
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmEmployeeOperationMapping));
            this.TbCntrl = new System.Windows.Forms.TabControl();
            this.Tbadd = new System.Windows.Forms.TabPage();
            this.LblInsRow = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxEmployeeOperation = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.DtpPeriodTo = new System.Windows.Forms.DateTimePicker();
            this.label3 = new System.Windows.Forms.Label();
            this.DtpPeriodFrom = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.LblOpHlp = new System.Windows.Forms.Label();
            this.TxtoperationName = new System.Windows.Forms.TextBox();
            this.TxtOperationCode = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TbEdit = new System.Windows.Forms.TabPage();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.GrdEmployee = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.Btnshowall = new System.Windows.Forms.Button();
            this.BtnGet = new System.Windows.Forms.Button();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtOp = new System.Windows.Forms.TextBox();
            this.TbCntrl.SuspendLayout();
            this.Tbadd.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxEmployeeOperation)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.TbEdit.SuspendLayout();
            this.groupBox4.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEmployee)).BeginInit();
            this.groupBox3.SuspendLayout();
            this.SuspendLayout();
            // 
            // TbCntrl
            // 
            this.TbCntrl.Controls.Add(this.Tbadd);
            this.TbCntrl.Controls.Add(this.TbEdit);
            this.TbCntrl.Dock = System.Windows.Forms.DockStyle.Fill;
            this.TbCntrl.Location = new System.Drawing.Point(0, 0);
            this.TbCntrl.Name = "TbCntrl";
            this.TbCntrl.SelectedIndex = 0;
            this.TbCntrl.Size = new System.Drawing.Size(789, 439);
            this.TbCntrl.TabIndex = 0;
            this.TbCntrl.SelectedIndexChanged += new System.EventHandler(this.TbCntrl_SelectedIndexChanged);
            // 
            // Tbadd
            // 
            this.Tbadd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Tbadd.Controls.Add(this.LblInsRow);
            this.Tbadd.Controls.Add(this.BtnSubmit);
            this.Tbadd.Controls.Add(this.LblHelp1);
            this.Tbadd.Controls.Add(this.LblDelRow);
            this.Tbadd.Controls.Add(this.BtnCancel);
            this.Tbadd.Controls.Add(this.groupBox2);
            this.Tbadd.Controls.Add(this.groupBox1);
            this.Tbadd.Location = new System.Drawing.Point(4, 22);
            this.Tbadd.Name = "Tbadd";
            this.Tbadd.Padding = new System.Windows.Forms.Padding(3);
            this.Tbadd.Size = new System.Drawing.Size(781, 413);
            this.Tbadd.TabIndex = 0;
            this.Tbadd.Text = "Add";
            // 
            // LblInsRow
            // 
            this.LblInsRow.AutoSize = true;
            this.LblInsRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsRow.Location = new System.Drawing.Point(645, 47);
            this.LblInsRow.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblInsRow.Name = "LblInsRow";
            this.LblInsRow.Size = new System.Drawing.Size(129, 15);
            this.LblInsRow.TabIndex = 69;
            this.LblInsRow.Text = "Press F3 To Insert Row";
            this.LblInsRow.Visible = false;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(326, 371);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 18;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(35, 47);
            this.LblHelp1.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(53, 15);
            this.LblHelp1.TabIndex = 68;
            this.LblHelp1.Text = "Press F1";
            this.LblHelp1.Visible = false;
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(342, 47);
            this.LblDelRow.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(131, 15);
            this.LblDelRow.TabIndex = 70;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            this.LblDelRow.Visible = false;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(409, 371);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 19;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FlxEmployeeOperation);
            this.groupBox2.Location = new System.Drawing.Point(5, 65);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(780, 299);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FlxEmployeeOperation
            // 
            this.FlxEmployeeOperation.Cols = 6;
            this.FlxEmployeeOperation.ColumnInfo = resources.GetString("FlxEmployeeOperation.ColumnInfo");
            this.FlxEmployeeOperation.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxEmployeeOperation.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlxEmployeeOperation.Location = new System.Drawing.Point(3, 16);
            this.FlxEmployeeOperation.Name = "FlxEmployeeOperation";
            this.FlxEmployeeOperation.NodeClosedPicture = null;
            this.FlxEmployeeOperation.NodeOpenPicture = null;
            this.FlxEmployeeOperation.OutlineCol = -1;
            this.FlxEmployeeOperation.Rows = 2;
            this.FlxEmployeeOperation.Size = new System.Drawing.Size(774, 280);
            this.FlxEmployeeOperation.TabIndex = 0;
            this.FlxEmployeeOperation.TreeColor = System.Drawing.Color.DarkGray;
            this.FlxEmployeeOperation.LeaveCell += new System.EventHandler(this.FlxEmployeeOperation_LeaveCell);
            this.FlxEmployeeOperation.EnterCell += new System.EventHandler(this.FlxEmployeeOperation_EnterCell);
            this.FlxEmployeeOperation.DoubleClick += new System.EventHandler(this.FlxEmployeeOperation_DoubleClick);
            this.FlxEmployeeOperation.Enter += new System.EventHandler(this.FlxEmployeeOperation_Enter);
            this.FlxEmployeeOperation.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxEmployeeOperation_KeyDown);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.DtpPeriodTo);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.DtpPeriodFrom);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.LblOpHlp);
            this.groupBox1.Controls.Add(this.TxtoperationName);
            this.groupBox1.Controls.Add(this.TxtOperationCode);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(775, 41);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // DtpPeriodTo
            // 
            this.DtpPeriodTo.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DtpPeriodTo.Location = new System.Drawing.Point(671, 13);
            this.DtpPeriodTo.Name = "DtpPeriodTo";
            this.DtpPeriodTo.Size = new System.Drawing.Size(100, 20);
            this.DtpPeriodTo.TabIndex = 19795;
            this.DtpPeriodTo.ValueChanged += new System.EventHandler(this.DtpPeriodTo_ValueChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(601, 15);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(66, 15);
            this.label3.TabIndex = 19794;
            this.label3.Text = "Period To :";
            // 
            // DtpPeriodFrom
            // 
            this.DtpPeriodFrom.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DtpPeriodFrom.Location = new System.Drawing.Point(454, 12);
            this.DtpPeriodFrom.Name = "DtpPeriodFrom";
            this.DtpPeriodFrom.Size = new System.Drawing.Size(100, 20);
            this.DtpPeriodFrom.TabIndex = 19793;
            this.DtpPeriodFrom.ValueChanged += new System.EventHandler(this.DtpPeriodFrom_ValueChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(369, 13);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(81, 15);
            this.label1.TabIndex = 19792;
            this.label1.Text = "Period From :";
            // 
            // LblOpHlp
            // 
            this.LblOpHlp.AutoSize = true;
            this.LblOpHlp.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblOpHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblOpHlp.Location = new System.Drawing.Point(288, 16);
            this.LblOpHlp.Name = "LblOpHlp";
            this.LblOpHlp.Size = new System.Drawing.Size(51, 14);
            this.LblOpHlp.TabIndex = 19791;
            this.LblOpHlp.Text = "Press F1";
            // 
            // TxtoperationName
            // 
            this.TxtoperationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtoperationName.Location = new System.Drawing.Point(88, 13);
            this.TxtoperationName.Name = "TxtoperationName";
            this.TxtoperationName.Size = new System.Drawing.Size(196, 20);
            this.TxtoperationName.TabIndex = 19790;
            this.TxtoperationName.DoubleClick += new System.EventHandler(this.TxtoperationName_DoubleClick);
            this.TxtoperationName.Enter += new System.EventHandler(this.TxtoperationName_Enter);
            this.TxtoperationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtoperationName_KeyDown);
            this.TxtoperationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtoperationName_KeyPress);
            this.TxtoperationName.Leave += new System.EventHandler(this.TxtoperationName_Leave);
            // 
            // TxtOperationCode
            // 
            this.TxtOperationCode.Location = new System.Drawing.Point(88, 13);
            this.TxtOperationCode.Name = "TxtOperationCode";
            this.TxtOperationCode.Size = new System.Drawing.Size(196, 20);
            this.TxtOperationCode.TabIndex = 19789;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(18, 15);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(67, 15);
            this.label2.TabIndex = 19788;
            this.label2.Text = "Operation :";
            // 
            // TbEdit
            // 
            this.TbEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbEdit.Controls.Add(this.groupBox4);
            this.TbEdit.Controls.Add(this.groupBox3);
            this.TbEdit.Location = new System.Drawing.Point(4, 22);
            this.TbEdit.Name = "TbEdit";
            this.TbEdit.Padding = new System.Windows.Forms.Padding(3);
            this.TbEdit.Size = new System.Drawing.Size(781, 413);
            this.TbEdit.TabIndex = 1;
            this.TbEdit.Text = "Edit";
            // 
            // groupBox4
            // 
            this.groupBox4.Controls.Add(this.GrdEmployee);
            this.groupBox4.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox4.Location = new System.Drawing.Point(3, 52);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(775, 358);
            this.groupBox4.TabIndex = 1;
            this.groupBox4.TabStop = false;
            this.groupBox4.Text = " ";
            // 
            // GrdEmployee
            // 
            this.GrdEmployee.AutoGenerateColumns = false;
            this.GrdEmployee.Cols = 6;
            this.GrdEmployee.ColumnInfo = resources.GetString("GrdEmployee.ColumnInfo");
            this.GrdEmployee.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GrdEmployee.Location = new System.Drawing.Point(89, 19);
            this.GrdEmployee.Name = "GrdEmployee";
            this.GrdEmployee.NodeClosedPicture = null;
            this.GrdEmployee.NodeOpenPicture = null;
            this.GrdEmployee.OutlineCol = -1;
            this.GrdEmployee.Rows = 2;
            this.GrdEmployee.Size = new System.Drawing.Size(546, 312);
            this.GrdEmployee.TabIndex = 1;
            this.GrdEmployee.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdEmployee.Click += new System.EventHandler(this.GrdEmployee_Click);
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.Btnshowall);
            this.groupBox3.Controls.Add(this.BtnGet);
            this.groupBox3.Controls.Add(this.label4);
            this.groupBox3.Controls.Add(this.TxtOp);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox3.Location = new System.Drawing.Point(3, 3);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(775, 49);
            this.groupBox3.TabIndex = 0;
            this.groupBox3.TabStop = false;
            this.groupBox3.Text = " ";
            // 
            // Btnshowall
            // 
            this.Btnshowall.BackColor = System.Drawing.Color.White;
            this.Btnshowall.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnshowall.BackgroundImage")));
            this.Btnshowall.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnshowall.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnshowall.ForeColor = System.Drawing.Color.White;
            this.Btnshowall.Location = new System.Drawing.Point(642, 11);
            this.Btnshowall.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Btnshowall.Name = "Btnshowall";
            this.Btnshowall.Size = new System.Drawing.Size(75, 30);
            this.Btnshowall.TabIndex = 20;
            this.Btnshowall.Text = "&ShowAll";
            this.Btnshowall.UseVisualStyleBackColor = false;
            this.Btnshowall.Click += new System.EventHandler(this.Btnshowall_Click);
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(560, 11);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 19;
            this.BtnGet.Text = "&Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Visible = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(154, 20);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(59, 13);
            this.label4.TabIndex = 1;
            this.label4.Text = "Operation :";
            // 
            // TxtOp
            // 
            this.TxtOp.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOp.Location = new System.Drawing.Point(216, 17);
            this.TxtOp.Name = "TxtOp";
            this.TxtOp.Size = new System.Drawing.Size(200, 20);
            this.TxtOp.TabIndex = 0;
            this.TxtOp.TextChanged += new System.EventHandler(this.TxtOp_TextChanged);
            this.TxtOp.DoubleClick += new System.EventHandler(this.TxtOp_DoubleClick);
            this.TxtOp.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtOp_KeyDown);
            this.TxtOp.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtOp_KeyPress);
            // 
            // FrmEmployeeOperationMapping
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(789, 439);
            this.Controls.Add(this.TbCntrl);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmEmployeeOperationMapping";
            this.Tag = "Employee Operation Mapping";
            this.Text = "Employee Operation Mapping";
            this.Load += new System.EventHandler(this.FrmEmployeeOperationMapping_Load);
            this.TbCntrl.ResumeLayout(false);
            this.Tbadd.ResumeLayout(false);
            this.Tbadd.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxEmployeeOperation)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.TbEdit.ResumeLayout(false);
            this.groupBox4.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdEmployee)).EndInit();
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCntrl;
        private System.Windows.Forms.TabPage Tbadd;
        private System.Windows.Forms.TabPage TbEdit;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxEmployeeOperation;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label LblOpHlp;
        private System.Windows.Forms.TextBox TxtoperationName;
        private System.Windows.Forms.TextBox TxtOperationCode;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.DateTimePicker DtpPeriodFrom;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker DtpPeriodTo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label LblInsRow;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblDelRow;
        private System.Windows.Forms.GroupBox groupBox4;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdEmployee;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.Button Btnshowall;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtOp;
    }
}