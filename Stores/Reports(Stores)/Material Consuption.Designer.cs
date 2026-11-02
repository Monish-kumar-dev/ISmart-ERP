namespace SWOT_MFG
{
    partial class FrmMaterial_Consuption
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMaterial_Consuption));
            this.GrpOptions = new System.Windows.Forms.GroupBox();
            this.LblHp6 = new System.Windows.Forms.Label();
            this.LblHp5 = new System.Windows.Forms.Label();
            this.TxtPartNo = new System.Windows.Forms.TextBox();
            this.lblPartno = new System.Windows.Forms.Label();
            this.TxtJobcardNo = new System.Windows.Forms.TextBox();
            this.lbljobcard = new System.Windows.Forms.Label();
            this.LblSDate = new System.Windows.Forms.Label();
            this._btnPrint = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.lblto = new System.Windows.Forms.Label();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.txtto = new System.Windows.Forms.TextBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.txtfrom = new System.Windows.Forms.TextBox();
            this.lblfrom = new System.Windows.Forms.Label();
            this.LblHp4 = new System.Windows.Forms.Label();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.lblType = new System.Windows.Forms.Label();
            this.lblLocationcode = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.c1FlexGrid1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GrpOptions.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).BeginInit();
            this.SuspendLayout();
            // 
            // GrpOptions
            // 
            this.GrpOptions.Controls.Add(this.LblHp6);
            this.GrpOptions.Controls.Add(this.LblHp5);
            this.GrpOptions.Controls.Add(this.TxtPartNo);
            this.GrpOptions.Controls.Add(this.lblPartno);
            this.GrpOptions.Controls.Add(this.TxtJobcardNo);
            this.GrpOptions.Controls.Add(this.lbljobcard);
            this.GrpOptions.Controls.Add(this.LblSDate);
            this.GrpOptions.Controls.Add(this._btnPrint);
            this.GrpOptions.Controls.Add(this.BtnProcess);
            this.GrpOptions.Controls.Add(this.BtnExcelExport);
            this.GrpOptions.Controls.Add(this.btnRefresh);
            this.GrpOptions.Controls.Add(this.lblto);
            this.GrpOptions.Controls.Add(this.dateTimePicker2);
            this.GrpOptions.Controls.Add(this.txtto);
            this.GrpOptions.Controls.Add(this.DTP1);
            this.GrpOptions.Controls.Add(this.txtfrom);
            this.GrpOptions.Controls.Add(this.lblfrom);
            this.GrpOptions.Controls.Add(this.LblHp4);
            this.GrpOptions.Controls.Add(this.TxtLocName);
            this.GrpOptions.Controls.Add(this.lblType);
            this.GrpOptions.Controls.Add(this.lblLocationcode);
            this.GrpOptions.Controls.Add(this.CmbType);
            this.GrpOptions.Controls.Add(this.TxtLocCode);
            this.GrpOptions.Location = new System.Drawing.Point(1, 2);
            this.GrpOptions.Name = "GrpOptions";
            this.GrpOptions.Size = new System.Drawing.Size(1169, 100);
            this.GrpOptions.TabIndex = 6;
            this.GrpOptions.TabStop = false;
            // 
            // LblHp6
            // 
            this.LblHp6.AutoSize = true;
            this.LblHp6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp6.ForeColor = System.Drawing.Color.Blue;
            this.LblHp6.Location = new System.Drawing.Point(627, 54);
            this.LblHp6.Name = "LblHp6";
            this.LblHp6.Size = new System.Drawing.Size(105, 15);
            this.LblHp6.TabIndex = 269;
            this.LblHp6.Text = "Press F1 For Help";
            this.LblHp6.Visible = false;
            // 
            // LblHp5
            // 
            this.LblHp5.AutoSize = true;
            this.LblHp5.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp5.ForeColor = System.Drawing.Color.Blue;
            this.LblHp5.Location = new System.Drawing.Point(288, 54);
            this.LblHp5.Name = "LblHp5";
            this.LblHp5.Size = new System.Drawing.Size(105, 15);
            this.LblHp5.TabIndex = 268;
            this.LblHp5.Text = "Press F1 For Help";
            this.LblHp5.Visible = false;
            // 
            // TxtPartNo
            // 
            this.TxtPartNo.Location = new System.Drawing.Point(435, 51);
            this.TxtPartNo.Name = "TxtPartNo";
            this.TxtPartNo.Size = new System.Drawing.Size(175, 20);
            this.TxtPartNo.TabIndex = 267;
            this.TxtPartNo.Tag = "S PartNo";
            this.TxtPartNo.DoubleClick += new System.EventHandler(this.TxtPartNo_DoubleClick);
            this.TxtPartNo.Enter += new System.EventHandler(this.TxtPartNo_Enter);
            this.TxtPartNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartNo_KeyDown);
            this.TxtPartNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartNo_KeyPress);
            this.TxtPartNo.Leave += new System.EventHandler(this.TxtPartNo_Leave);
            // 
            // lblPartno
            // 
            this.lblPartno.AutoSize = true;
            this.lblPartno.Location = new System.Drawing.Point(389, 55);
            this.lblPartno.Name = "lblPartno";
            this.lblPartno.Size = new System.Drawing.Size(46, 13);
            this.lblPartno.TabIndex = 266;
            this.lblPartno.Text = "PartNo :";
            // 
            // TxtJobcardNo
            // 
            this.TxtJobcardNo.Location = new System.Drawing.Point(87, 51);
            this.TxtJobcardNo.Name = "TxtJobcardNo";
            this.TxtJobcardNo.Size = new System.Drawing.Size(199, 20);
            this.TxtJobcardNo.TabIndex = 265;
            this.TxtJobcardNo.Tag = "S JobCardNo";
            this.TxtJobcardNo.DoubleClick += new System.EventHandler(this.TxtJobcardNo_DoubleClick);
            this.TxtJobcardNo.Enter += new System.EventHandler(this.TxtJobcardNo_Enter);
            this.TxtJobcardNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtJobcardNo_KeyDown);
            this.TxtJobcardNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtJobcardNo_KeyPress);
            this.TxtJobcardNo.Leave += new System.EventHandler(this.TxtJobcardNo_Leave);
            // 
            // lbljobcard
            // 
            this.lbljobcard.AutoSize = true;
            this.lbljobcard.Location = new System.Drawing.Point(14, 55);
            this.lbljobcard.Name = "lbljobcard";
            this.lbljobcard.Size = new System.Drawing.Size(66, 13);
            this.lbljobcard.TabIndex = 264;
            this.lbljobcard.Text = "JobCardNo :";
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(720, 22);
            this.LblSDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(77, 15);
            this.LblSDate.TabIndex = 263;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // _btnPrint
            // 
            this._btnPrint.BackColor = System.Drawing.SystemColors.ButtonFace;
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Location = new System.Drawing.Point(1063, 47);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(98, 26);
            this._btnPrint.TabIndex = 128;
            this._btnPrint.Text = "&Print";
            this._btnPrint.UseVisualStyleBackColor = false;
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.Location = new System.Drawing.Point(961, 47);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(90, 26);
            this.BtnProcess.TabIndex = 218;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Location = new System.Drawing.Point(1063, 15);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(96, 26);
            this.BtnExcelExport.TabIndex = 129;
            this.BtnExcelExport.Text = "Export to &Excel";
            this.BtnExcelExport.UseVisualStyleBackColor = false;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // btnRefresh
            // 
            this.btnRefresh.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(960, 15);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(90, 26);
            this.btnRefresh.TabIndex = 219;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.UseVisualStyleBackColor = false;
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // lblto
            // 
            this.lblto.AutoSize = true;
            this.lblto.Location = new System.Drawing.Point(794, 24);
            this.lblto.Name = "lblto";
            this.lblto.Size = new System.Drawing.Size(40, 13);
            this.lblto.TabIndex = 250;
            this.lblto.Text = "To Dt :";
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(936, 21);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(20, 20);
            this.dateTimePicker2.TabIndex = 249;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            this.dateTimePicker2.Validated += new System.EventHandler(this.dateTimePicker2_Validated);
            // 
            // txtto
            // 
            this.txtto.Location = new System.Drawing.Point(837, 21);
            this.txtto.Name = "txtto";
            this.txtto.Size = new System.Drawing.Size(100, 20);
            this.txtto.TabIndex = 248;
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(699, 20);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(19, 20);
            this.DTP1.TabIndex = 247;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // txtfrom
            // 
            this.txtfrom.Location = new System.Drawing.Point(600, 20);
            this.txtfrom.Name = "txtfrom";
            this.txtfrom.Size = new System.Drawing.Size(100, 20);
            this.txtfrom.TabIndex = 246;
            this.txtfrom.Enter += new System.EventHandler(this.txtfrom_Enter);
            this.txtfrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtfrom_KeyPress);
            this.txtfrom.Leave += new System.EventHandler(this.txtfrom_Leave);
            // 
            // lblfrom
            // 
            this.lblfrom.AutoSize = true;
            this.lblfrom.Location = new System.Drawing.Point(549, 24);
            this.lblfrom.Name = "lblfrom";
            this.lblfrom.Size = new System.Drawing.Size(50, 13);
            this.lblfrom.TabIndex = 244;
            this.lblfrom.Text = "From Dt :";
            // 
            // LblHp4
            // 
            this.LblHp4.AutoSize = true;
            this.LblHp4.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp4.ForeColor = System.Drawing.Color.Blue;
            this.LblHp4.Location = new System.Drawing.Point(287, 20);
            this.LblHp4.Name = "LblHp4";
            this.LblHp4.Size = new System.Drawing.Size(105, 15);
            this.LblHp4.TabIndex = 243;
            this.LblHp4.Text = "Press F1 For Help";
            this.LblHp4.Visible = false;
            // 
            // TxtLocName
            // 
            this.TxtLocName.Location = new System.Drawing.Point(185, 17);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.Size = new System.Drawing.Size(100, 20);
            this.TxtLocName.TabIndex = 2;
            this.TxtLocName.Tag = "S item Name";
            this.TxtLocName.TextChanged += new System.EventHandler(this.TxtLocName_TextChanged);
            // 
            // lblType
            // 
            this.lblType.AutoSize = true;
            this.lblType.Location = new System.Drawing.Point(389, 23);
            this.lblType.Name = "lblType";
            this.lblType.Size = new System.Drawing.Size(37, 13);
            this.lblType.TabIndex = 4;
            this.lblType.Text = "Type :";
            // 
            // lblLocationcode
            // 
            this.lblLocationcode.AutoSize = true;
            this.lblLocationcode.Location = new System.Drawing.Point(3, 17);
            this.lblLocationcode.Name = "lblLocationcode";
            this.lblLocationcode.Size = new System.Drawing.Size(79, 13);
            this.lblLocationcode.TabIndex = 0;
            this.lblLocationcode.Text = "Location Code:";
            // 
            // CmbType
            // 
            this.CmbType.BackColor = System.Drawing.Color.White;
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Jobcard Wise",
            "Part Wise"});
            this.CmbType.Location = new System.Drawing.Point(426, 19);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(121, 21);
            this.CmbType.TabIndex = 3;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.Location = new System.Drawing.Point(86, 17);
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.Size = new System.Drawing.Size(100, 20);
            this.TxtLocCode.TabIndex = 1;
            this.TxtLocCode.Tag = "S Location Code";
            this.TxtLocCode.TextChanged += new System.EventHandler(this.TxtLocCode_TextChanged);
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            this.TxtLocCode.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            // 
            // c1FlexGrid1
            // 
            this.c1FlexGrid1.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.c1FlexGrid1.AllowEditing = false;
            this.c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.c1FlexGrid1.ColumnInfo = resources.GetString("c1FlexGrid1.ColumnInfo");
            this.c1FlexGrid1.Location = new System.Drawing.Point(9, 100);
            this.c1FlexGrid1.Name = "c1FlexGrid1";
            this.c1FlexGrid1.Rows.DefaultSize = 19;
            this.c1FlexGrid1.Size = new System.Drawing.Size(1036, 334);
            this.c1FlexGrid1.TabIndex = 7;
            // 
            // FrmMaterial_Consuption
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1178, 462);
            this.Controls.Add(this.c1FlexGrid1);
            this.Controls.Add(this.GrpOptions);
            this.Name = "FrmMaterial_Consuption";
            this.Text = "Material Consuption";
            this.Load += new System.EventHandler(this.FrmMaterialConsuption_Load);
            this.GrpOptions.ResumeLayout(false);
            this.GrpOptions.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpOptions;
        private System.Windows.Forms.Label LblHp6;
        private System.Windows.Forms.Label LblHp5;
        private System.Windows.Forms.TextBox TxtPartNo;
        private System.Windows.Forms.Label lblPartno;
        private System.Windows.Forms.TextBox TxtJobcardNo;
        private System.Windows.Forms.Label lbljobcard;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Label lblto;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        private System.Windows.Forms.TextBox txtto;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox txtfrom;
        private System.Windows.Forms.Label lblfrom;
        private System.Windows.Forms.Label LblHp4;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.Label lblType;
        private System.Windows.Forms.Label lblLocationcode;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.TextBox TxtLocCode;
        private C1.Win.C1FlexGrid.C1FlexGrid c1FlexGrid1;
    }
}