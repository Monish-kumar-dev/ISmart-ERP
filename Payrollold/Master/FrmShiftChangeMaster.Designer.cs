namespace SWOT_MFG
{
    partial class FrmShiftChangeMaster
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmShiftChangeMaster));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.TpAdd = new System.Windows.Forms.TabPage();
            this.FlxGrdRotatioansft = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GrpShift = new System.Windows.Forms.GroupBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.LblS2 = new System.Windows.Forms.Label();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.LblShiftName = new System.Windows.Forms.Label();
            this.label15 = new System.Windows.Forms.Label();
            this.LblHp2 = new System.Windows.Forms.Label();
            this.Btnprocess = new System.Windows.Forms.Button();
            this.S3 = new System.Windows.Forms.Label();
            this.S2 = new System.Windows.Forms.Label();
            this.S1 = new System.Windows.Forms.Label();
            this.txtEndTime = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.TxtShiftCode = new System.Windows.Forms.TextBox();
            this.LblShiftCode = new System.Windows.Forms.Label();
            this.Txtstarttime = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.TxtshiftName = new System.Windows.Forms.TextBox();
            this.label11 = new System.Windows.Forms.Label();
            this.LblWorkingHours = new System.Windows.Forms.Label();
            this.TxttotalWork = new System.Windows.Forms.TextBox();
            this.Txtshift = new System.Windows.Forms.TextBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.TpEdit = new System.Windows.Forms.TabPage();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.button1 = new System.Windows.Forms.Button();
            this.LblHelp = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdShift = new System.Windows.Forms.DataGridView();
            this.Column3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewImageColumn();
            this.TxtSShiftCode = new System.Windows.Forms.TextBox();
            this.LblSShiftCode = new System.Windows.Forms.Label();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.tabControl1.SuspendLayout();
            this.TpAdd.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdRotatioansft)).BeginInit();
            this.GrpShift.SuspendLayout();
            this.TpEdit.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdShift)).BeginInit();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.TpAdd);
            this.tabControl1.Controls.Add(this.TpEdit);
            this.tabControl1.Location = new System.Drawing.Point(2, 3);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(929, 526);
            this.tabControl1.TabIndex = 6;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // TpAdd
            // 
            this.TpAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.TpAdd.Controls.Add(this.FlxGrdRotatioansft);
            this.TpAdd.Controls.Add(this.GrpShift);
            this.TpAdd.Controls.Add(this.BtnCancel);
            this.TpAdd.Controls.Add(this.BtnSubmit);
            this.TpAdd.Controls.Add(this.LblMandatory);
            this.TpAdd.Location = new System.Drawing.Point(4, 22);
            this.TpAdd.Name = "TpAdd";
            this.TpAdd.Padding = new System.Windows.Forms.Padding(3);
            this.TpAdd.Size = new System.Drawing.Size(921, 500);
            this.TpAdd.TabIndex = 0;
            this.TpAdd.Text = "Add";
            // 
            // FlxGrdRotatioansft
            // 
            this.FlxGrdRotatioansft.ColumnInfo = resources.GetString("FlxGrdRotatioansft.ColumnInfo");
            this.FlxGrdRotatioansft.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdRotatioansft.Location = new System.Drawing.Point(6, 109);
            this.FlxGrdRotatioansft.Name = "FlxGrdRotatioansft";
            this.FlxGrdRotatioansft.Rows.Count = 2;
            this.FlxGrdRotatioansft.Rows.DefaultSize = 20;
            this.FlxGrdRotatioansft.Size = new System.Drawing.Size(909, 339);
            this.FlxGrdRotatioansft.StyleInfo = resources.GetString("FlxGrdRotatioansft.StyleInfo");
            this.FlxGrdRotatioansft.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxGrdRotatioansft.TabIndex = 7;
            this.FlxGrdRotatioansft.Tag = "SSO";
            this.FlxGrdRotatioansft.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.System;
            this.FlxGrdRotatioansft.Click += new System.EventHandler(this.FlxGrdRotationsft_Click);
            this.FlxGrdRotatioansft.DoubleClick += new System.EventHandler(this.FlxGrdRotationsft_DoubleClick);
            this.FlxGrdRotatioansft.Enter += new System.EventHandler(this.FlxGrdRotationsft_Enter);
            this.FlxGrdRotatioansft.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxGrdRoatationsft_KeyDown);
            this.FlxGrdRotatioansft.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxGrdRotationsft_KeyPress);
            // 
            // GrpShift
            // 
            this.GrpShift.Controls.Add(this.DTP1);
            this.GrpShift.Controls.Add(this.label1);
            this.GrpShift.Controls.Add(this.TxtFromDate);
            this.GrpShift.Controls.Add(this.label2);
            this.GrpShift.Controls.Add(this.DTP2);
            this.GrpShift.Controls.Add(this.LblS2);
            this.GrpShift.Controls.Add(this.TxtToDate);
            this.GrpShift.Controls.Add(this.LblShiftName);
            this.GrpShift.Controls.Add(this.label15);
            this.GrpShift.Controls.Add(this.LblHp2);
            this.GrpShift.Controls.Add(this.Btnprocess);
            this.GrpShift.Controls.Add(this.S3);
            this.GrpShift.Controls.Add(this.S2);
            this.GrpShift.Controls.Add(this.S1);
            this.GrpShift.Controls.Add(this.txtEndTime);
            this.GrpShift.Controls.Add(this.label9);
            this.GrpShift.Controls.Add(this.TxtShiftCode);
            this.GrpShift.Controls.Add(this.LblShiftCode);
            this.GrpShift.Controls.Add(this.Txtstarttime);
            this.GrpShift.Controls.Add(this.label10);
            this.GrpShift.Controls.Add(this.TxtshiftName);
            this.GrpShift.Controls.Add(this.label11);
            this.GrpShift.Controls.Add(this.LblWorkingHours);
            this.GrpShift.Controls.Add(this.TxttotalWork);
            this.GrpShift.Controls.Add(this.Txtshift);
            this.GrpShift.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpShift.Location = new System.Drawing.Point(6, 3);
            this.GrpShift.Name = "GrpShift";
            this.GrpShift.Size = new System.Drawing.Size(909, 100);
            this.GrpShift.TabIndex = 106;
            this.GrpShift.TabStop = false;
            this.GrpShift.Text = "Shift";
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(174, 20);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 457;
            this.DTP1.TabStop = false;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(194, 23);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 456;
            this.label1.Text = "*";
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDate.Location = new System.Drawing.Point(97, 20);
            this.TxtFromDate.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtFromDate.MaxLength = 150;
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.Size = new System.Drawing.Size(78, 21);
            this.TxtFromDate.TabIndex = 450;
            this.TxtFromDate.Tag = "D From Date";
            this.TxtFromDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDate_KeyPress);
            this.TxtFromDate.Validated += new System.EventHandler(this.TxtFromDate_Validated);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(24, 23);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(71, 15);
            this.label2.TabIndex = 455;
            this.label2.Text = "From Date :";
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(351, 20);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 21);
            this.DTP2.TabIndex = 454;
            this.DTP2.TabStop = false;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(371, 23);
            this.LblS2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 453;
            this.LblS2.Text = "*";
            // 
            // TxtToDate
            // 
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(274, 20);
            this.TxtToDate.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtToDate.MaxLength = 150;
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(78, 21);
            this.TxtToDate.TabIndex = 451;
            this.TxtToDate.Tag = "D To Date";
            this.TxtToDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToDate_KeyPress);
            this.TxtToDate.Validated += new System.EventHandler(this.TxtToDate_Validated);
            // 
            // LblShiftName
            // 
            this.LblShiftName.AutoSize = true;
            this.LblShiftName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblShiftName.Location = new System.Drawing.Point(212, 23);
            this.LblShiftName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblShiftName.Name = "LblShiftName";
            this.LblShiftName.Size = new System.Drawing.Size(56, 15);
            this.LblShiftName.TabIndex = 452;
            this.LblShiftName.Text = "To Date :";
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.ForeColor = System.Drawing.Color.Blue;
            this.label15.Location = new System.Drawing.Point(276, 47);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(12, 15);
            this.label15.TabIndex = 115;
            this.label15.Text = "*";
            // 
            // LblHp2
            // 
            this.LblHp2.AutoSize = true;
            this.LblHp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp2.ForeColor = System.Drawing.Color.Blue;
            this.LblHp2.Location = new System.Drawing.Point(294, 48);
            this.LblHp2.Name = "LblHp2";
            this.LblHp2.Size = new System.Drawing.Size(105, 15);
            this.LblHp2.TabIndex = 107;
            this.LblHp2.Text = "Press F1 For Help";
            this.LblHp2.Visible = false;
            // 
            // Btnprocess
            // 
            this.Btnprocess.BackColor = System.Drawing.Color.White;
            this.Btnprocess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnprocess.BackgroundImage")));
            this.Btnprocess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnprocess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnprocess.ForeColor = System.Drawing.Color.White;
            this.Btnprocess.Location = new System.Drawing.Point(702, 34);
            this.Btnprocess.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Btnprocess.Name = "Btnprocess";
            this.Btnprocess.Size = new System.Drawing.Size(100, 34);
            this.Btnprocess.TabIndex = 6;
            this.Btnprocess.Text = "&Process";
            this.Btnprocess.UseVisualStyleBackColor = false;
            this.Btnprocess.Visible = false;
            this.Btnprocess.Click += new System.EventHandler(this.Btnprocess_Click);
            // 
            // S3
            // 
            this.S3.AutoSize = true;
            this.S3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.S3.ForeColor = System.Drawing.Color.Blue;
            this.S3.Location = new System.Drawing.Point(631, 75);
            this.S3.Name = "S3";
            this.S3.Size = new System.Drawing.Size(58, 15);
            this.S3.TabIndex = 113;
            this.S3.Text = "(HH:MM)";
            this.S3.Visible = false;
            // 
            // S2
            // 
            this.S2.AutoSize = true;
            this.S2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.S2.ForeColor = System.Drawing.Color.Blue;
            this.S2.Location = new System.Drawing.Point(631, 49);
            this.S2.Name = "S2";
            this.S2.Size = new System.Drawing.Size(58, 15);
            this.S2.TabIndex = 112;
            this.S2.Text = "(HH:MM)";
            this.S2.Visible = false;
            // 
            // S1
            // 
            this.S1.AutoSize = true;
            this.S1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.S1.ForeColor = System.Drawing.Color.Blue;
            this.S1.Location = new System.Drawing.Point(631, 24);
            this.S1.Name = "S1";
            this.S1.Size = new System.Drawing.Size(58, 15);
            this.S1.TabIndex = 106;
            this.S1.Text = "(HH:MM)";
            this.S1.Visible = false;
            // 
            // txtEndTime
            // 
            this.txtEndTime.BackColor = System.Drawing.Color.Gainsboro;
            this.txtEndTime.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtEndTime.Enabled = false;
            this.txtEndTime.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtEndTime.Location = new System.Drawing.Point(513, 46);
            this.txtEndTime.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.txtEndTime.MaxLength = 50;
            this.txtEndTime.Name = "txtEndTime";
            this.txtEndTime.Size = new System.Drawing.Size(110, 21);
            this.txtEndTime.TabIndex = 110;
            this.txtEndTime.Tag = "";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(444, 47);
            this.label9.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(66, 15);
            this.label9.TabIndex = 111;
            this.label9.Text = "End Time :";
            // 
            // TxtShiftCode
            // 
            this.TxtShiftCode.BackColor = System.Drawing.Color.White;
            this.TxtShiftCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtShiftCode.Enabled = false;
            this.TxtShiftCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtShiftCode.Location = new System.Drawing.Point(97, 72);
            this.TxtShiftCode.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtShiftCode.MaxLength = 50;
            this.TxtShiftCode.Name = "TxtShiftCode";
            this.TxtShiftCode.ReadOnly = true;
            this.TxtShiftCode.Size = new System.Drawing.Size(136, 21);
            this.TxtShiftCode.TabIndex = 0;
            this.TxtShiftCode.TabStop = false;
            this.TxtShiftCode.Tag = "S EntryNo";
            // 
            // LblShiftCode
            // 
            this.LblShiftCode.AutoSize = true;
            this.LblShiftCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblShiftCode.Location = new System.Drawing.Point(36, 74);
            this.LblShiftCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblShiftCode.Name = "LblShiftCode";
            this.LblShiftCode.Size = new System.Drawing.Size(59, 15);
            this.LblShiftCode.TabIndex = 4;
            this.LblShiftCode.Text = "Entry No :";
            // 
            // Txtstarttime
            // 
            this.Txtstarttime.BackColor = System.Drawing.Color.Gainsboro;
            this.Txtstarttime.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtstarttime.Enabled = false;
            this.Txtstarttime.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Txtstarttime.Location = new System.Drawing.Point(513, 21);
            this.Txtstarttime.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Txtstarttime.MaxLength = 50;
            this.Txtstarttime.Name = "Txtstarttime";
            this.Txtstarttime.Size = new System.Drawing.Size(110, 21);
            this.Txtstarttime.TabIndex = 108;
            this.Txtstarttime.Tag = "";
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(438, 24);
            this.label10.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(72, 15);
            this.label10.TabIndex = 109;
            this.label10.Text = "Start Time  :";
            // 
            // TxtshiftName
            // 
            this.TxtshiftName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtshiftName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtshiftName.Location = new System.Drawing.Point(97, 46);
            this.TxtshiftName.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtshiftName.MaxLength = 150;
            this.TxtshiftName.Name = "TxtshiftName";
            this.TxtshiftName.Size = new System.Drawing.Size(174, 21);
            this.TxtshiftName.TabIndex = 5;
            this.TxtshiftName.Tag = "S Shift";
            this.TxtshiftName.DoubleClick += new System.EventHandler(this.TxtshiftName_DoubleClick);
            this.TxtshiftName.Enter += new System.EventHandler(this.TxtshiftName_Enter);
            this.TxtshiftName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtshiftName_KeyDown);
            this.TxtshiftName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtshiftName_KeyPress);
            this.TxtshiftName.Leave += new System.EventHandler(this.TxtshiftName_Leave);
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.Location = new System.Drawing.Point(21, 49);
            this.label11.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(74, 15);
            this.label11.TabIndex = 101;
            this.label11.Text = "Shift Name :";
            // 
            // LblWorkingHours
            // 
            this.LblWorkingHours.AutoSize = true;
            this.LblWorkingHours.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblWorkingHours.Location = new System.Drawing.Point(416, 74);
            this.LblWorkingHours.Name = "LblWorkingHours";
            this.LblWorkingHours.Size = new System.Drawing.Size(94, 15);
            this.LblWorkingHours.TabIndex = 107;
            this.LblWorkingHours.Text = "Working Hours :";
            // 
            // TxttotalWork
            // 
            this.TxttotalWork.BackColor = System.Drawing.Color.Gainsboro;
            this.TxttotalWork.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxttotalWork.Enabled = false;
            this.TxttotalWork.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxttotalWork.Location = new System.Drawing.Point(513, 72);
            this.TxttotalWork.Name = "TxttotalWork";
            this.TxttotalWork.Size = new System.Drawing.Size(110, 21);
            this.TxttotalWork.TabIndex = 106;
            this.TxttotalWork.Tag = "";
            // 
            // Txtshift
            // 
            this.Txtshift.BackColor = System.Drawing.SystemColors.Window;
            this.Txtshift.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtshift.Enabled = false;
            this.Txtshift.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Txtshift.Location = new System.Drawing.Point(97, 46);
            this.Txtshift.Name = "Txtshift";
            this.Txtshift.Size = new System.Drawing.Size(110, 21);
            this.Txtshift.TabIndex = 114;
            this.Txtshift.Tag = " ";
            this.Txtshift.Visible = false;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(460, 453);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 9;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(360, 453);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 8;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(805, 472);
            this.LblMandatory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // TpEdit
            // 
            this.TpEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.TpEdit.Controls.Add(this.GrpEdit);
            this.TpEdit.Location = new System.Drawing.Point(4, 22);
            this.TpEdit.Name = "TpEdit";
            this.TpEdit.Padding = new System.Windows.Forms.Padding(3);
            this.TpEdit.Size = new System.Drawing.Size(921, 500);
            this.TpEdit.TabIndex = 1;
            this.TpEdit.Text = "Edit";
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.button1);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.GrdShift);
            this.GrpEdit.Controls.Add(this.TxtSShiftCode);
            this.GrpEdit.Controls.Add(this.LblSShiftCode);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(7, 5);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.GrpEdit.Size = new System.Drawing.Size(907, 479);
            this.GrpEdit.TabIndex = 1;
            this.GrpEdit.TabStop = false;
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(650, 24);
            this.button1.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(92, 34);
            this.button1.TabIndex = 5;
            this.button1.Text = "&Refresh";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(430, 33);
            this.LblHelp.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(542, 24);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(92, 34);
            this.BtnShowAll.TabIndex = 1;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdShift
            // 
            this.GrdShift.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdShift.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdShift.ColumnHeadersHeight = 40;
            this.GrdShift.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdShift.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column1,
            this.Column2,
            this.Column5,
            this.Column6,
            this.Column7,
            this.Column3,
            this.Column4});
            this.GrdShift.GridColor = System.Drawing.Color.Black;
            this.GrdShift.Location = new System.Drawing.Point(57, 80);
            this.GrdShift.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.GrdShift.Name = "GrdShift";
            this.GrdShift.RowHeadersWidth = 70;
            this.GrdShift.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdShift.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdShift.Size = new System.Drawing.Size(809, 305);
            this.GrdShift.TabIndex = 2;
            this.GrdShift.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdShift_CellContentClick);
            this.GrdShift.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdShift_RowsAdded);
            this.GrdShift.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdShift_RowsRemoved);
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Edit";
            this.Column3.Image = ((System.Drawing.Image)(resources.GetObject("Column3.Image")));
            this.Column3.Name = "Column3";
            this.Column3.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column3.Width = 50;
            // 
            // Column4
            // 
            this.Column4.HeaderText = "Delete";
            this.Column4.Image = ((System.Drawing.Image)(resources.GetObject("Column4.Image")));
            this.Column4.Name = "Column4";
            this.Column4.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column4.Width = 50;
            // 
            // TxtSShiftCode
            // 
            this.TxtSShiftCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSShiftCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSShiftCode.Location = new System.Drawing.Point(261, 30);
            this.TxtSShiftCode.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtSShiftCode.Name = "TxtSShiftCode";
            this.TxtSShiftCode.Size = new System.Drawing.Size(153, 21);
            this.TxtSShiftCode.TabIndex = 0;
            this.TxtSShiftCode.Tag = "";
            this.TxtSShiftCode.TextChanged += new System.EventHandler(this.TxtSShiftCode_TextChanged);
            this.TxtSShiftCode.DoubleClick += new System.EventHandler(this.TxtSShiftCode_DoubleClick);
            this.TxtSShiftCode.Enter += new System.EventHandler(this.TxtSShiftCode_Enter);
            this.TxtSShiftCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSShiftCode_KeyDown);
            this.TxtSShiftCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSShiftCode_KeyPress);
            this.TxtSShiftCode.Leave += new System.EventHandler(this.TxtSShiftCode_Leave);
            // 
            // LblSShiftCode
            // 
            this.LblSShiftCode.AutoSize = true;
            this.LblSShiftCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSShiftCode.Location = new System.Drawing.Point(189, 33);
            this.LblSShiftCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSShiftCode.Name = "LblSShiftCode";
            this.LblSShiftCode.Size = new System.Drawing.Size(59, 15);
            this.LblSShiftCode.TabIndex = 3;
            this.LblSShiftCode.Text = "Entry No :";
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.Width = 50;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.Width = 50;
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Entry No";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "From Date";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "To Date";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Shift Name";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            this.dataGridViewTextBoxColumn4.Width = 120;
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.HeaderText = "Department Code";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.ReadOnly = true;
            this.dataGridViewTextBoxColumn5.Visible = false;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Entry No";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column1.Width = 150;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "From Date";
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            // 
            // Column5
            // 
            this.Column5.HeaderText = "To Date";
            this.Column5.Name = "Column5";
            this.Column5.ReadOnly = true;
            // 
            // Column6
            // 
            this.Column6.HeaderText = "Shift Name";
            this.Column6.Name = "Column6";
            this.Column6.ReadOnly = true;
            this.Column6.Width = 120;
            // 
            // Column7
            // 
            this.Column7.HeaderText = "Department Code";
            this.Column7.Name = "Column7";
            this.Column7.ReadOnly = true;
            this.Column7.Visible = false;
            // 
            // dataGridViewTextBoxColumn6
            // 
            this.dataGridViewTextBoxColumn6.HeaderText = "Department Name";
            this.dataGridViewTextBoxColumn6.Name = "dataGridViewTextBoxColumn6";
            this.dataGridViewTextBoxColumn6.ReadOnly = true;
            this.dataGridViewTextBoxColumn6.Width = 150;
            // 
            // FrmShiftChangeMaster
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(931, 527);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmShiftChangeMaster";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Shift Change Master";
            this.Activated += new System.EventHandler(this.FrmShift_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmShift_FormClosing);
            this.Load += new System.EventHandler(this.FrmShift_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmShift_KeyPress);
            this.tabControl1.ResumeLayout(false);
            this.TpAdd.ResumeLayout(false);
            this.TpAdd.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdRotatioansft)).EndInit();
            this.GrpShift.ResumeLayout(false);
            this.GrpShift.PerformLayout();
            this.TpEdit.ResumeLayout(false);
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdShift)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage TpAdd;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdRotatioansft;
        private System.Windows.Forms.Button Btnprocess;
        private System.Windows.Forms.GroupBox GrpShift;
        private System.Windows.Forms.Label LblHp2;
        private System.Windows.Forms.Label S3;
        private System.Windows.Forms.Label S2;
        private System.Windows.Forms.Label S1;
        private System.Windows.Forms.TextBox txtEndTime;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.TextBox Txtstarttime;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.TextBox TxtshiftName;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.Label LblWorkingHours;
        private System.Windows.Forms.TextBox TxttotalWork;
        private System.Windows.Forms.TextBox Txtshift;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.TextBox TxtShiftCode;
        private System.Windows.Forms.Label LblShiftCode;
        private System.Windows.Forms.TabPage TpEdit;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.DataGridView GrdShift;
        private System.Windows.Forms.TextBox TxtSShiftCode;
        private System.Windows.Forms.Label LblSShiftCode;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.Label label15;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtFromDate;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.Label LblShiftName;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column5;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column6;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column7;
        private System.Windows.Forms.DataGridViewImageColumn Column3;
        private System.Windows.Forms.DataGridViewImageColumn Column4;
    }
}