namespace SWOT_MFG
{
    partial class FrmPayElementMappingRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPayElementMappingRpt));
            this.FlxGrdSalaryProcess = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GrpBox1 = new System.Windows.Forms.GroupBox();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSalaryProcess)).BeginInit();
            this.GrpBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // FlxGrdSalaryProcess
            // 
            this.FlxGrdSalaryProcess.BackColor = System.Drawing.Color.White;
            this.FlxGrdSalaryProcess.ColumnInfo = resources.GetString("FlxGrdSalaryProcess.ColumnInfo");
            this.FlxGrdSalaryProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdSalaryProcess.Location = new System.Drawing.Point(0, 99);
            this.FlxGrdSalaryProcess.Name = "FlxGrdSalaryProcess";
            this.FlxGrdSalaryProcess.Rows.DefaultSize = 20;
            this.FlxGrdSalaryProcess.Size = new System.Drawing.Size(1324, 421);
            this.FlxGrdSalaryProcess.StyleInfo = resources.GetString("FlxGrdSalaryProcess.StyleInfo");
            this.FlxGrdSalaryProcess.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxGrdSalaryProcess.TabIndex = 4;
            this.FlxGrdSalaryProcess.Tag = "";
            this.FlxGrdSalaryProcess.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.System;
            this.FlxGrdSalaryProcess.Click += new System.EventHandler(this.FlxGrdSalaryProcess_Click);
            // 
            // GrpBox1
            // 
            this.GrpBox1.Controls.Add(this.btnRefresh);
            this.GrpBox1.Controls.Add(this.TxtEmployeeName);
            this.GrpBox1.Controls.Add(this.label6);
            this.GrpBox1.Controls.Add(this.TxtEmployeeCode);
            this.GrpBox1.Controls.Add(this.button1);
            this.GrpBox1.Controls.Add(this.BtnExport);
            this.GrpBox1.Controls.Add(this.BtnProcess);
            this.GrpBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.GrpBox1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpBox1.Location = new System.Drawing.Point(0, 0);
            this.GrpBox1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpBox1.Name = "GrpBox1";
            this.GrpBox1.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpBox1.Size = new System.Drawing.Size(1336, 94);
            this.GrpBox1.TabIndex = 75;
            this.GrpBox1.TabStop = false;
            this.GrpBox1.Enter += new System.EventHandler(this.GrpBox1_Enter);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(775, 32);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(93, 30);
            this.btnRefresh.TabIndex = 486;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click_1);
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Enabled = false;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(196, 35);
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.Size = new System.Drawing.Size(196, 21);
            this.TxtEmployeeName.TabIndex = 485;
            this.TxtEmployeeName.TextChanged += new System.EventHandler(this.TxtEmployeeName_TextChanged);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(26, 35);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(68, 15);
            this.label6.TabIndex = 484;
            this.label6.Text = "Employee :";
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(97, 35);
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.Size = new System.Drawing.Size(100, 21);
            this.TxtEmployeeCode.TabIndex = 483;
            this.TxtEmployeeCode.TextChanged += new System.EventHandler(this.TxtEmployeeCode_TextChanged);
            this.TxtEmployeeCode.DoubleClick += new System.EventHandler(this.TxtEmployeeCode_DoubleClick);
            this.TxtEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeCode_KeyDown);
            this.TxtEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeCode_KeyPress);
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.Location = new System.Drawing.Point(674, 32);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(93, 30);
            this.button1.TabIndex = 432;
            this.button1.Text = "&Print";
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(571, 32);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(93, 30);
            this.BtnExport.TabIndex = 431;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.SystemColors.ControlText;
            this.BtnProcess.Location = new System.Drawing.Point(469, 32);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(93, 30);
            this.BtnProcess.TabIndex = 2;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // FrmPayElementMappingRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1336, 524);
            this.Controls.Add(this.GrpBox1);
            this.Controls.Add(this.FlxGrdSalaryProcess);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPayElementMappingRpt";
            this.Tag = "Pay Element Mapping Report";
            this.Text = "Pay Element Mapping Report";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.SalaryProcessRpt_FormClosing);
            this.Load += new System.EventHandler(this.SalaryProcessRpt_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSalaryProcess)).EndInit();
            this.GrpBox1.ResumeLayout(false);
            this.GrpBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdSalaryProcess;
        private System.Windows.Forms.GroupBox GrpBox1;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
    }
}