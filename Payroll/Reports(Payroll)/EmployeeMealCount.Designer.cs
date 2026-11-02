namespace SWOT_MFG
{
    partial class EmployeeMealCount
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(EmployeeMealCount));
            this.TxtDeptCode = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtEmpCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtEmpName = new System.Windows.Forms.TextBox();
            this.TxtDeptName = new System.Windows.Forms.TextBox();
            this.FlxPurcIndex = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblF11 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.BtnExport = new System.Windows.Forms.Button();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtCompanyId = new System.Windows.Forms.TextBox();
            this.TxtCompanyName = new System.Windows.Forms.TextBox();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.ChckTotal = new System.Windows.Forms.CheckBox();
            ((System.ComponentModel.ISupportInitialize)(this.FlxPurcIndex)).BeginInit();
            this.SuspendLayout();
            // 
            // TxtDeptCode
            // 
            this.TxtDeptCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDeptCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeptCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDeptCode.Location = new System.Drawing.Point(117, 45);
            this.TxtDeptCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDeptCode.MaxLength = 150;
            this.TxtDeptCode.Name = "TxtDeptCode";
            this.TxtDeptCode.ReadOnly = true;
            this.TxtDeptCode.Size = new System.Drawing.Size(78, 21);
            this.TxtDeptCode.TabIndex = 6703;
            this.TxtDeptCode.Tag = "S Department Code";
            this.TxtDeptCode.TextChanged += new System.EventHandler(this.TxtDeptCode_TextChanged);
            this.TxtDeptCode.DoubleClick += new System.EventHandler(this.TxtDeptCode_DoubleClick);
            this.TxtDeptCode.Enter += new System.EventHandler(this.TxtDeptCode_Enter);
            this.TxtDeptCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDeptCode_KeyDown);
            this.TxtDeptCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDeptCode_KeyPress);
            this.TxtDeptCode.Leave += new System.EventHandler(this.TxtDeptCode_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(15, 45);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(96, 13);
            this.label3.TabIndex = 6702;
            this.label3.Text = "Department Code :";
            this.label3.Click += new System.EventHandler(this.label3_Click);
            // 
            // TxtEmpCode
            // 
            this.TxtEmpCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmpCode.Location = new System.Drawing.Point(117, 14);
            this.TxtEmpCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmpCode.MaxLength = 150;
            this.TxtEmpCode.Name = "TxtEmpCode";
            this.TxtEmpCode.ReadOnly = true;
            this.TxtEmpCode.Size = new System.Drawing.Size(78, 21);
            this.TxtEmpCode.TabIndex = 6696;
            this.TxtEmpCode.Tag = "S Item Name";
            this.TxtEmpCode.TextChanged += new System.EventHandler(this.TxtEmpCode_TextChanged);
            this.TxtEmpCode.DoubleClick += new System.EventHandler(this.TxtEmpCode_DoubleClick);
            this.TxtEmpCode.Enter += new System.EventHandler(this.TxtEmpCode_Enter);
            this.TxtEmpCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmpCode_KeyDown);
            this.TxtEmpCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmpCode_KeyPress);
            this.TxtEmpCode.Leave += new System.EventHandler(this.TxtEmpCode_Leave);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(24, 14);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(87, 13);
            this.label1.TabIndex = 6695;
            this.label1.Text = "Employee Code :";
            this.label1.Click += new System.EventHandler(this.label1_Click);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(992, 33);
            this.button1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(83, 34);
            this.button1.TabIndex = 6707;
            this.button1.Text = "Refresh";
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
            this.BtnSubmit.Location = new System.Drawing.Point(829, 33);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(76, 34);
            this.BtnSubmit.TabIndex = 6701;
            this.BtnSubmit.Text = "Process";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtEmpName
            // 
            this.TxtEmpName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmpName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmpName.Location = new System.Drawing.Point(193, 14);
            this.TxtEmpName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmpName.MaxLength = 150;
            this.TxtEmpName.Name = "TxtEmpName";
            this.TxtEmpName.ReadOnly = true;
            this.TxtEmpName.Size = new System.Drawing.Size(198, 21);
            this.TxtEmpName.TabIndex = 6708;
            this.TxtEmpName.Tag = "S Department Code";
            this.TxtEmpName.TextChanged += new System.EventHandler(this.TxtEmpName_TextChanged);
            // 
            // TxtDeptName
            // 
            this.TxtDeptName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDeptName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeptName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDeptName.Location = new System.Drawing.Point(193, 45);
            this.TxtDeptName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDeptName.MaxLength = 150;
            this.TxtDeptName.Name = "TxtDeptName";
            this.TxtDeptName.ReadOnly = true;
            this.TxtDeptName.Size = new System.Drawing.Size(198, 21);
            this.TxtDeptName.TabIndex = 6709;
            this.TxtDeptName.Tag = "S Department Code";
            this.TxtDeptName.TextChanged += new System.EventHandler(this.TxtDeptName_TextChanged);
            // 
            // FlxPurcIndex
            // 
            this.FlxPurcIndex.AllowEditing = false;
            this.FlxPurcIndex.ColumnInfo = resources.GetString("FlxPurcIndex.ColumnInfo");
            this.FlxPurcIndex.Font = new System.Drawing.Font("Calibri", 9.75F);
            this.FlxPurcIndex.Location = new System.Drawing.Point(13, 74);
            this.FlxPurcIndex.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.FlxPurcIndex.Name = "FlxPurcIndex";
            this.FlxPurcIndex.Rows.Count = 2;
            this.FlxPurcIndex.Rows.DefaultSize = 22;
            this.FlxPurcIndex.Size = new System.Drawing.Size(1084, 407);
            this.FlxPurcIndex.StyleInfo = resources.GetString("FlxPurcIndex.StyleInfo");
            this.FlxPurcIndex.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxPurcIndex.TabIndex = 6714;
            // 
            // LblF11
            // 
            this.LblF11.AutoSize = true;
            this.LblF11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF11.ForeColor = System.Drawing.Color.Blue;
            this.LblF11.Location = new System.Drawing.Point(395, 14);
            this.LblF11.Name = "LblF11";
            this.LblF11.Size = new System.Drawing.Size(55, 15);
            this.LblF11.TabIndex = 6715;
            this.LblF11.Text = "Press F1";
            this.LblF11.Visible = false;
            this.LblF11.Click += new System.EventHandler(this.LblF11_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(395, 45);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(55, 15);
            this.label2.TabIndex = 6716;
            this.label2.Text = "Press F1";
            this.label2.Visible = false;
            this.label2.Click += new System.EventHandler(this.label2_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(911, 33);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(74, 34);
            this.BtnExport.TabIndex = 6717;
            this.BtnExport.Text = "Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(452, 45);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(88, 13);
            this.label4.TabIndex = 6710;
            this.label4.Text = "Company Name :";
            // 
            // TxtCompanyId
            // 
            this.TxtCompanyId.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCompanyId.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCompanyId.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCompanyId.Location = new System.Drawing.Point(547, 45);
            this.TxtCompanyId.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCompanyId.MaxLength = 150;
            this.TxtCompanyId.Name = "TxtCompanyId";
            this.TxtCompanyId.ReadOnly = true;
            this.TxtCompanyId.Size = new System.Drawing.Size(60, 21);
            this.TxtCompanyId.TabIndex = 6718;
            this.TxtCompanyId.Tag = "S Department Code";
            this.TxtCompanyId.DoubleClick += new System.EventHandler(this.TxtCompanyId_DoubleClick);
            // 
            // TxtCompanyName
            // 
            this.TxtCompanyName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCompanyName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCompanyName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCompanyName.Location = new System.Drawing.Point(606, 45);
            this.TxtCompanyName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCompanyName.MaxLength = 150;
            this.TxtCompanyName.Name = "TxtCompanyName";
            this.TxtCompanyName.ReadOnly = true;
            this.TxtCompanyName.Size = new System.Drawing.Size(198, 21);
            this.TxtCompanyName.TabIndex = 6719;
            this.TxtCompanyName.Tag = "S Department Code";
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(618, 14);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.MinimumSize = new System.Drawing.Size(4, 21);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 6723;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(547, 14);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(85, 21);
            this.TxtFrom.TabIndex = 6722;
            this.TxtFrom.Tag = "D FromDate";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(498, 14);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 6721;
            this.LblFrom.Text = "From :";
            // 
            // DTP6
            // 
            this.DTP6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP6.Location = new System.Drawing.Point(749, 14);
            this.DTP6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(19, 21);
            this.DTP6.TabIndex = 6726;
            this.DTP6.ValueChanged += new System.EventHandler(this.DTP6_ValueChanged);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(680, 14);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(85, 21);
            this.TxtTo.TabIndex = 6725;
            this.TxtTo.Tag = "D ToDate";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(651, 14);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 6724;
            this.LblTo.Text = "To :";
            // 
            // ChckTotal
            // 
            this.ChckTotal.AutoSize = true;
            this.ChckTotal.Location = new System.Drawing.Point(797, 14);
            this.ChckTotal.Name = "ChckTotal";
            this.ChckTotal.Size = new System.Drawing.Size(81, 17);
            this.ChckTotal.TabIndex = 6727;
            this.ChckTotal.Text = "Total Count";
            this.ChckTotal.UseVisualStyleBackColor = true;
            this.ChckTotal.CheckedChanged += new System.EventHandler(this.ChckTotal_CheckedChanged);
            // 
            // EmployeeMealCount
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1110, 487);
            this.Controls.Add(this.ChckTotal);
            this.Controls.Add(this.DTP6);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.LblTo);
            this.Controls.Add(this.DTP5);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.LblFrom);
            this.Controls.Add(this.TxtCompanyName);
            this.Controls.Add(this.TxtCompanyId);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.LblF11);
            this.Controls.Add(this.FlxPurcIndex);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.TxtDeptName);
            this.Controls.Add(this.TxtEmpName);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.TxtDeptCode);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.TxtEmpCode);
            this.Controls.Add(this.label1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "EmployeeMealCount";
            this.Text = "EmployeeMealCount";
            this.Load += new System.EventHandler(this.EmployeeReport_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlxPurcIndex)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.TextBox TxtDeptCode;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox TxtEmpCode;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtEmpName;
        private System.Windows.Forms.TextBox TxtDeptName;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxPurcIndex;
        private System.Windows.Forms.Label LblF11;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtCompanyId;
        private System.Windows.Forms.TextBox TxtCompanyName;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.DateTimePicker DTP6;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.CheckBox ChckTotal;
    }
}