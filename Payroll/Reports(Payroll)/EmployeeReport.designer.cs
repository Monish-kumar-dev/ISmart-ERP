namespace SWOT_MFG
{
    partial class EmployeeReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(EmployeeReport));
            this.TxtDeptCode = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtEmpCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtEmpName = new System.Windows.Forms.TextBox();
            this.TxtDeptName = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label5 = new System.Windows.Forms.Label();
            this.CmbCat = new System.Windows.Forms.ComboBox();
            this.FlxPurcIndex = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblF11 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.BtnExport = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.FlxPurcIndex)).BeginInit();
            this.SuspendLayout();
            // 
            // TxtDeptCode
            // 
            this.TxtDeptCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDeptCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeptCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDeptCode.Location = new System.Drawing.Point(137, 42);
            this.TxtDeptCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDeptCode.MaxLength = 150;
            this.TxtDeptCode.Name = "TxtDeptCode";
            this.TxtDeptCode.ReadOnly = true;
            this.TxtDeptCode.Size = new System.Drawing.Size(106, 21);
            this.TxtDeptCode.TabIndex = 6703;
            this.TxtDeptCode.Tag = "S Department Code";
            this.TxtDeptCode.DoubleClick += new System.EventHandler(this.TxtDeptCode_DoubleClick);
            this.TxtDeptCode.Enter += new System.EventHandler(this.TxtDeptCode_Enter);
            this.TxtDeptCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDeptCode_KeyDown);
            this.TxtDeptCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDeptCode_KeyPress);
            this.TxtDeptCode.Leave += new System.EventHandler(this.TxtDeptCode_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(35, 45);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(96, 13);
            this.label3.TabIndex = 6702;
            this.label3.Text = "Department Code :";
            // 
            // TxtEmpCode
            // 
            this.TxtEmpCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmpCode.Location = new System.Drawing.Point(137, 16);
            this.TxtEmpCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmpCode.MaxLength = 150;
            this.TxtEmpCode.Name = "TxtEmpCode";
            this.TxtEmpCode.ReadOnly = true;
            this.TxtEmpCode.Size = new System.Drawing.Size(106, 21);
            this.TxtEmpCode.TabIndex = 6696;
            this.TxtEmpCode.Tag = "S Item Name";
            this.TxtEmpCode.DoubleClick += new System.EventHandler(this.TxtEmpCode_DoubleClick);
            this.TxtEmpCode.Enter += new System.EventHandler(this.TxtEmpCode_Enter);
            this.TxtEmpCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmpCode_KeyDown);
            this.TxtEmpCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmpCode_KeyPress);
            this.TxtEmpCode.Leave += new System.EventHandler(this.TxtEmpCode_Leave);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(44, 20);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(87, 13);
            this.label1.TabIndex = 6695;
            this.label1.Text = "Employee Code :";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(992, 21);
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
            this.BtnSubmit.Location = new System.Drawing.Point(829, 21);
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
            this.TxtEmpName.Location = new System.Drawing.Point(241, 16);
            this.TxtEmpName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmpName.MaxLength = 150;
            this.TxtEmpName.Name = "TxtEmpName";
            this.TxtEmpName.ReadOnly = true;
            this.TxtEmpName.Size = new System.Drawing.Size(198, 21);
            this.TxtEmpName.TabIndex = 6708;
            this.TxtEmpName.Tag = "S Department Code";
            // 
            // TxtDeptName
            // 
            this.TxtDeptName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDeptName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeptName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDeptName.Location = new System.Drawing.Point(241, 42);
            this.TxtDeptName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDeptName.MaxLength = 150;
            this.TxtDeptName.Name = "TxtDeptName";
            this.TxtDeptName.ReadOnly = true;
            this.TxtDeptName.Size = new System.Drawing.Size(198, 21);
            this.TxtDeptName.TabIndex = 6709;
            this.TxtDeptName.Tag = "S Department Code";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(548, 18);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(86, 13);
            this.label4.TabIndex = 6710;
            this.label4.Text = "Employee Type :";
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Location = new System.Drawing.Point(641, 16);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(172, 21);
            this.CmbType.TabIndex = 6711;
            this.CmbType.Tag = "S Department";
            this.CmbType.Enter += new System.EventHandler(this.CmbType_Enter);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(530, 45);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(104, 13);
            this.label5.TabIndex = 6712;
            this.label5.Text = "Employee Category :";
            // 
            // CmbCat
            // 
            this.CmbCat.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbCat.FormattingEnabled = true;
            this.CmbCat.Location = new System.Drawing.Point(641, 42);
            this.CmbCat.Name = "CmbCat";
            this.CmbCat.Size = new System.Drawing.Size(172, 21);
            this.CmbCat.TabIndex = 6713;
            this.CmbCat.Tag = "S Department";
            this.CmbCat.Enter += new System.EventHandler(this.CmbCat_Enter);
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
            this.LblF11.Location = new System.Drawing.Point(450, 17);
            this.LblF11.Name = "LblF11";
            this.LblF11.Size = new System.Drawing.Size(55, 15);
            this.LblF11.TabIndex = 6715;
            this.LblF11.Text = "Press F1";
            this.LblF11.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(450, 45);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(55, 15);
            this.label2.TabIndex = 6716;
            this.label2.Text = "Press F1";
            this.label2.Visible = false;
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(911, 21);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(74, 34);
            this.BtnExport.TabIndex = 6717;
            this.BtnExport.Text = "Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // EmployeeReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1110, 487);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.LblF11);
            this.Controls.Add(this.FlxPurcIndex);
            this.Controls.Add(this.CmbCat);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.CmbType);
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
            this.Name = "EmployeeReport";
            this.Text = "EmployeeReport";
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
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.ComboBox CmbCat;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxPurcIndex;
        private System.Windows.Forms.Label LblF11;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button BtnExport;
    }
}