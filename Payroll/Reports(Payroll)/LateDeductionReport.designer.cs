namespace SWOT_MFG
{
    partial class LateDeductionReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(LateDeductionReport));
            this.label3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtEmpCode = new System.Windows.Forms.TextBox();
            this.TxtEmpName = new System.Windows.Forms.TextBox();
            this.LblF11 = new System.Windows.Forms.Label();
            this.GrdLateDeduction = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLateDeduction)).BeginInit();
            this.SuspendLayout();
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(680, 17);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(15, 18);
            this.label3.TabIndex = 453;
            this.label3.Text = "*";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(824, 18);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(15, 18);
            this.label1.TabIndex = 452;
            this.label1.Text = "*";
            // 
            // DTP6
            // 
            this.DTP6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP6.Location = new System.Drawing.Point(798, 16);
            this.DTP6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(19, 21);
            this.DTP6.TabIndex = 451;
            this.DTP6.ValueChanged += new System.EventHandler(this.DTP6_ValueChanged);
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(657, 16);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.MinimumSize = new System.Drawing.Size(4, 21);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 450;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(729, 16);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(85, 21);
            this.TxtTo.TabIndex = 449;
            this.TxtTo.Tag = "D ToDate";
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(586, 16);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(85, 21);
            this.TxtFrom.TabIndex = 448;
            this.TxtFrom.Tag = "D FromDate";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(700, 18);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 447;
            this.LblTo.Text = "To :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(540, 18);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 446;
            this.LblFrom.Text = "From :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.SystemColors.ControlText;
            this.BtnProcess.Location = new System.Drawing.Point(845, 14);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(93, 28);
            this.BtnProcess.TabIndex = 454;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(45, 15);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(100, 15);
            this.label2.TabIndex = 458;
            this.label2.Text = "Employee Code :";
            // 
            // TxtEmpCode
            // 
            this.TxtEmpCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmpCode.Location = new System.Drawing.Point(150, 15);
            this.TxtEmpCode.MaxLength = 25;
            this.TxtEmpCode.Name = "TxtEmpCode";
            this.TxtEmpCode.ReadOnly = true;
            this.TxtEmpCode.Size = new System.Drawing.Size(121, 21);
            this.TxtEmpCode.TabIndex = 459;
            this.TxtEmpCode.Tag = "";
            this.TxtEmpCode.DockChanged += new System.EventHandler(this.TxtEmpCode_DockChanged);
            this.TxtEmpCode.DoubleClick += new System.EventHandler(this.TxtEmpCode_DoubleClick);
            this.TxtEmpCode.Enter += new System.EventHandler(this.TxtEmpCode_Enter);
            this.TxtEmpCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmpCode_KeyDown);
            this.TxtEmpCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmpCode_KeyPress);
            this.TxtEmpCode.Leave += new System.EventHandler(this.TxtEmpCode_Leave);
            // 
            // TxtEmpName
            // 
            this.TxtEmpName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmpName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpName.Enabled = false;
            this.TxtEmpName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmpName.Location = new System.Drawing.Point(268, 15);
            this.TxtEmpName.MaxLength = 25;
            this.TxtEmpName.Name = "TxtEmpName";
            this.TxtEmpName.ReadOnly = true;
            this.TxtEmpName.Size = new System.Drawing.Size(209, 21);
            this.TxtEmpName.TabIndex = 460;
            this.TxtEmpName.Tag = "";
            // 
            // LblF11
            // 
            this.LblF11.AutoSize = true;
            this.LblF11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF11.ForeColor = System.Drawing.Color.Blue;
            this.LblF11.Location = new System.Drawing.Point(480, 17);
            this.LblF11.Name = "LblF11";
            this.LblF11.Size = new System.Drawing.Size(55, 15);
            this.LblF11.TabIndex = 6694;
            this.LblF11.Text = "Press F1";
            this.LblF11.Visible = false;
            // 
            // GrdLateDeduction
            // 
            this.GrdLateDeduction.AllowEditing = false;
            this.GrdLateDeduction.AllowFiltering = true;
            this.GrdLateDeduction.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Rows;
            this.GrdLateDeduction.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            this.GrdLateDeduction.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdLateDeduction.BackColor = System.Drawing.Color.White;
            this.GrdLateDeduction.ColumnInfo = resources.GetString("GrdLateDeduction.ColumnInfo");
            this.GrdLateDeduction.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdLateDeduction.ForeColor = System.Drawing.Color.Black;
            this.GrdLateDeduction.Location = new System.Drawing.Point(4, 57);
            this.GrdLateDeduction.Name = "GrdLateDeduction";
            this.GrdLateDeduction.Rows.Count = 2;
            this.GrdLateDeduction.Rows.DefaultSize = 20;
            this.GrdLateDeduction.Rows.Fixed = 2;
            this.GrdLateDeduction.Size = new System.Drawing.Size(1094, 430);
            this.GrdLateDeduction.StyleInfo = resources.GetString("GrdLateDeduction.StyleInfo");
            this.GrdLateDeduction.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdLateDeduction.TabIndex = 6695;
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(987, 14);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 457;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Image = ((System.Drawing.Image)(resources.GetObject("BtnPrint.Image")));
            this.BtnPrint.Location = new System.Drawing.Point(1025, 14);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(33, 28);
            this.BtnPrint.TabIndex = 456;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(944, 14);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(38, 28);
            this.BtnRefresh.TabIndex = 455;
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // LateDeductionReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1103, 487);
            this.Controls.Add(this.GrdLateDeduction);
            this.Controls.Add(this.LblF11);
            this.Controls.Add(this.TxtEmpName);
            this.Controls.Add(this.TxtEmpCode);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.BtnExcelExport);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.BtnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.DTP6);
            this.Controls.Add(this.DTP5);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.LblTo);
            this.Controls.Add(this.LblFrom);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "LateDeductionReport";
            this.Text = "Late Deduction Report";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.LateDeductionReport_FormClosing);
            this.Load += new System.EventHandler(this.LateDeductionReport_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdLateDeduction)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker DTP6;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtEmpCode;
        private System.Windows.Forms.TextBox TxtEmpName;
        private System.Windows.Forms.Label LblF11;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdLateDeduction;

    }
}