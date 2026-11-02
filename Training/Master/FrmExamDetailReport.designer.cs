namespace SWOT_MFG
{
    partial class FrmExamDetailReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmExamDetailReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this._btnPrint = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblHp4 = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.TxtProgramName = new System.Windows.Forms.TextBox();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxGrdEmpDetails = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdEmpDetails)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TxtEmployeeName);
            this.groupBox1.Controls.Add(this.btnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this._btnPrint);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.TxtToDate);
            this.groupBox1.Controls.Add(this.LblTo);
            this.groupBox1.Controls.Add(this.LblHp4);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtFromDate);
            this.groupBox1.Controls.Add(this.LblFrom);
            this.groupBox1.Controls.Add(this.TxtProgramName);
            this.groupBox1.Controls.Add(this.TxtEmployeeCode);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(917, 110);
            this.groupBox1.TabIndex = 2;
            this.groupBox1.TabStop = false;
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BackColor = System.Drawing.Color.White;
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(194, 29);
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.ReadOnly = true;
            this.TxtEmployeeName.Size = new System.Drawing.Size(122, 21);
            this.TxtEmployeeName.TabIndex = 452;
            this.TxtEmployeeName.Tag = "";
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(679, 24);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(90, 26);
            this.btnRefresh.TabIndex = 451;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(677, 58);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(90, 26);
            this.BtnProcess.TabIndex = 450;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExcelExport.Location = new System.Drawing.Point(775, 24);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(96, 26);
            this.BtnExcelExport.TabIndex = 449;
            this.BtnExcelExport.Text = "Export to &Excel";
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this._btnPrint.Location = new System.Drawing.Point(773, 58);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(98, 26);
            this._btnPrint.TabIndex = 448;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(322, 61);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(105, 15);
            this.label2.TabIndex = 244;
            this.label2.Text = "Press F1 For Help";
            this.label2.Visible = false;
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(598, 59);
            this.DTP2.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP2.MinimumSize = new System.Drawing.Size(4, 21);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 21);
            this.DTP2.TabIndex = 262;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // TxtToDate
            // 
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(514, 59);
            this.TxtToDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(85, 21);
            this.TxtToDate.TabIndex = 261;
            this.TxtToDate.TextChanged += new System.EventHandler(this.TxtToDate_TextChanged);
            this.TxtToDate.Validated += new System.EventHandler(this.TxtToDate_Validated);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(479, 61);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 260;
            this.LblTo.Text = "To :";
            // 
            // LblHp4
            // 
            this.LblHp4.AutoSize = true;
            this.LblHp4.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp4.ForeColor = System.Drawing.Color.Blue;
            this.LblHp4.Location = new System.Drawing.Point(322, 31);
            this.LblHp4.Name = "LblHp4";
            this.LblHp4.Size = new System.Drawing.Size(105, 15);
            this.LblHp4.TabIndex = 243;
            this.LblHp4.Text = "Press F1 For Help";
            this.LblHp4.Visible = false;
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(598, 29);
            this.DTP1.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP1.MinimumSize = new System.Drawing.Size(4, 21);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 259;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP5_Validated);
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDate.Location = new System.Drawing.Point(514, 29);
            this.TxtFromDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.Size = new System.Drawing.Size(85, 21);
            this.TxtFromDate.TabIndex = 258;
            this.TxtFromDate.TextChanged += new System.EventHandler(this.TxtFromDate_TextChanged);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(466, 31);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 257;
            this.LblFrom.Text = "From :";
            // 
            // TxtProgramName
            // 
            this.TxtProgramName.BackColor = System.Drawing.Color.White;
            this.TxtProgramName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProgramName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProgramName.Location = new System.Drawing.Point(121, 59);
            this.TxtProgramName.Name = "TxtProgramName";
            this.TxtProgramName.ReadOnly = true;
            this.TxtProgramName.Size = new System.Drawing.Size(195, 21);
            this.TxtProgramName.TabIndex = 233;
            this.TxtProgramName.Tag = "";
            this.TxtProgramName.DoubleClick += new System.EventHandler(this.TxtProgramName_DoubleClick);
            this.TxtProgramName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProgramName_KeyDown);
            this.TxtProgramName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProgramName_KeyPress);
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BackColor = System.Drawing.Color.White;
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(121, 29);
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.ReadOnly = true;
            this.TxtEmployeeCode.Size = new System.Drawing.Size(73, 21);
            this.TxtEmployeeCode.TabIndex = 232;
            this.TxtEmployeeCode.Tag = "";
            this.TxtEmployeeCode.DoubleClick += new System.EventHandler(this.TxtEmployeeCode_DoubleClick);
            this.TxtEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeCode_KeyDown);
            this.TxtEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeCode_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(17, 61);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(98, 15);
            this.label1.TabIndex = 231;
            this.label1.Text = "Program Name :";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(47, 31);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(68, 15);
            this.label6.TabIndex = 230;
            this.label6.Text = "Employee :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FlxGrdEmpDetails);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.groupBox2.Location = new System.Drawing.Point(0, 108);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(917, 369);
            this.groupBox2.TabIndex = 3;
            this.groupBox2.TabStop = false;
            // 
            // FlxGrdEmpDetails
            // 
            this.FlxGrdEmpDetails.AllowEditing = false;
            this.FlxGrdEmpDetails.BackColor = System.Drawing.Color.White;
            this.FlxGrdEmpDetails.ColumnInfo = resources.GetString("FlxGrdEmpDetails.ColumnInfo");
            this.FlxGrdEmpDetails.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxGrdEmpDetails.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxGrdEmpDetails.ForeColor = System.Drawing.Color.Black;
            this.FlxGrdEmpDetails.Location = new System.Drawing.Point(3, 16);
            this.FlxGrdEmpDetails.Name = "FlxGrdEmpDetails";
            this.FlxGrdEmpDetails.Rows.DefaultSize = 19;
            this.FlxGrdEmpDetails.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Column;
            this.FlxGrdEmpDetails.Size = new System.Drawing.Size(911, 350);
            this.FlxGrdEmpDetails.StyleInfo = resources.GetString("FlxGrdEmpDetails.StyleInfo");
            this.FlxGrdEmpDetails.TabIndex = 463;
            // 
            // FrmExamDetailReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(917, 477);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmExamDetailReport";
            this.Tag = "Exam Detail Report";
            this.Text = "Exam Detail Report";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmExamDetailReport_FormClosing);
            this.Load += new System.EventHandler(this.FrmExamDetailReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdEmpDetails)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtProgramName;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.TextBox TxtFromDate;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblHp4;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdEmpDetails;
    }
}