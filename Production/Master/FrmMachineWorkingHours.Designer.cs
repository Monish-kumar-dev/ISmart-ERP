namespace SWOT_MFG
{
    partial class FrmMachineWorkingHours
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMachineWorkingHours));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TblCtrlPurIndNote = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.GrpIdle = new System.Windows.Forms.GroupBox();
            this.label18 = new System.Windows.Forms.Label();
            this.LblReDelRow = new System.Windows.Forms.Label();
            this.lblhelp4 = new System.Windows.Forms.Label();
            this.BtnCancelIdle = new System.Windows.Forms.Button();
            this.BtnOkIdle = new System.Windows.Forms.Button();
            this.TxtIdle = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.GrdReason = new SWOT_MFG.DataGridViewEx();
            this.Column21 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column23 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column26 = new SWOT_MFG.TimeFormat.TimeFormatColumn();
            this.FlexPackingSlipNew = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.DtPFrom = new System.Windows.Forms.DateTimePicker();
            this.label13 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtPlanDt = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtDespatchPlanNo = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblMand = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblGrdF1Help2 = new System.Windows.Forms.Label();
            this.LblF2DelRow = new System.Windows.Forms.Label();
            this.LblF3RowIns = new System.Windows.Forms.Label();
            this.LblPurIntNo = new System.Windows.Forms.Label();
            this.txtPurIndNo = new System.Windows.Forms.TextBox();
            this.txtAccyr = new System.Windows.Forms.TextBox();
            this.txtDt = new System.Windows.Forms.TextBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblPurIntDate = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.FlexGrdEPackingS = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtSPackingNo = new System.Windows.Forms.TextBox();
            this.LblPurIndNo = new System.Windows.Forms.Label();
            this.TblCtrlPurIndNote.SuspendLayout();
            this.Add.SuspendLayout();
            this.GrpIdle.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdReason)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlexPackingSlipNew)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexGrdEPackingS)).BeginInit();
            this.SuspendLayout();
            // 
            // TblCtrlPurIndNote
            // 
            this.TblCtrlPurIndNote.Controls.Add(this.Add);
            this.TblCtrlPurIndNote.Controls.Add(this.Edit);
            this.TblCtrlPurIndNote.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TblCtrlPurIndNote.Location = new System.Drawing.Point(3, 3);
            this.TblCtrlPurIndNote.Name = "TblCtrlPurIndNote";
            this.TblCtrlPurIndNote.SelectedIndex = 0;
            this.TblCtrlPurIndNote.Size = new System.Drawing.Size(1173, 508);
            this.TblCtrlPurIndNote.TabIndex = 1;
            this.TblCtrlPurIndNote.TabStop = false;
            this.TblCtrlPurIndNote.SelectedIndexChanged += new System.EventHandler(this.TblCtrlPurIndNote_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Add.Controls.Add(this.GrpIdle);
            this.Add.Controls.Add(this.FlexPackingSlipNew);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.TxtFromDate);
            this.Add.Controls.Add(this.DtPFrom);
            this.Add.Controls.Add(this.label13);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.TxtPlanDt);
            this.Add.Controls.Add(this.label6);
            this.Add.Controls.Add(this.TxtDespatchPlanNo);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtLocationName);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.TxtLocationCode);
            this.Add.Controls.Add(this.LblMand);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblGrdF1Help2);
            this.Add.Controls.Add(this.LblF2DelRow);
            this.Add.Controls.Add(this.LblF3RowIns);
            this.Add.Controls.Add(this.LblPurIntNo);
            this.Add.Controls.Add(this.txtPurIndNo);
            this.Add.Controls.Add(this.txtAccyr);
            this.Add.Controls.Add(this.txtDt);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.LblPurIntDate);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1165, 480);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.Click += new System.EventHandler(this.Add_Click);
            // 
            // GrpIdle
            // 
            this.GrpIdle.BackColor = System.Drawing.Color.LightSkyBlue;
            this.GrpIdle.Controls.Add(this.label18);
            this.GrpIdle.Controls.Add(this.LblReDelRow);
            this.GrpIdle.Controls.Add(this.lblhelp4);
            this.GrpIdle.Controls.Add(this.BtnCancelIdle);
            this.GrpIdle.Controls.Add(this.BtnOkIdle);
            this.GrpIdle.Controls.Add(this.TxtIdle);
            this.GrpIdle.Controls.Add(this.label3);
            this.GrpIdle.Controls.Add(this.GrdReason);
            this.GrpIdle.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpIdle.ForeColor = System.Drawing.Color.Blue;
            this.GrpIdle.Location = new System.Drawing.Point(307, 99);
            this.GrpIdle.Name = "GrpIdle";
            this.GrpIdle.Size = new System.Drawing.Size(571, 283);
            this.GrpIdle.TabIndex = 349;
            this.GrpIdle.TabStop = false;
            this.GrpIdle.Visible = false;
            // 
            // label18
            // 
            this.label18.AutoSize = true;
            this.label18.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label18.ForeColor = System.Drawing.Color.Black;
            this.label18.Location = new System.Drawing.Point(170, 4);
            this.label18.Name = "label18";
            this.label18.Size = new System.Drawing.Size(185, 15);
            this.label18.TabIndex = 62;
            this.label18.Text = "Machine Idle Hours Reason";
            // 
            // LblReDelRow
            // 
            this.LblReDelRow.AutoSize = true;
            this.LblReDelRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblReDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblReDelRow.Location = new System.Drawing.Point(354, 59);
            this.LblReDelRow.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblReDelRow.Name = "LblReDelRow";
            this.LblReDelRow.Size = new System.Drawing.Size(131, 15);
            this.LblReDelRow.TabIndex = 61;
            this.LblReDelRow.Text = "Press F2 To Delete Row";
            this.LblReDelRow.Visible = false;
            // 
            // lblhelp4
            // 
            this.lblhelp4.AutoSize = true;
            this.lblhelp4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp4.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp4.Location = new System.Drawing.Point(99, 59);
            this.lblhelp4.Name = "lblhelp4";
            this.lblhelp4.Size = new System.Drawing.Size(102, 15);
            this.lblhelp4.TabIndex = 45;
            this.lblhelp4.Text = "Press F1 For Help";
            this.lblhelp4.Visible = false;
            // 
            // BtnCancelIdle
            // 
            this.BtnCancelIdle.BackColor = System.Drawing.Color.White;
            this.BtnCancelIdle.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancelIdle.BackgroundImage")));
            this.BtnCancelIdle.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancelIdle.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancelIdle.ForeColor = System.Drawing.Color.White;
            this.BtnCancelIdle.Location = new System.Drawing.Point(266, 244);
            this.BtnCancelIdle.Name = "BtnCancelIdle";
            this.BtnCancelIdle.Size = new System.Drawing.Size(80, 30);
            this.BtnCancelIdle.TabIndex = 26;
            this.BtnCancelIdle.Text = "&Cancel";
            this.BtnCancelIdle.UseVisualStyleBackColor = false;
            this.BtnCancelIdle.Click += new System.EventHandler(this.BtnCancelIdle_Click);
            // 
            // BtnOkIdle
            // 
            this.BtnOkIdle.BackColor = System.Drawing.Color.White;
            this.BtnOkIdle.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnOkIdle.BackgroundImage")));
            this.BtnOkIdle.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnOkIdle.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnOkIdle.ForeColor = System.Drawing.Color.White;
            this.BtnOkIdle.Location = new System.Drawing.Point(186, 244);
            this.BtnOkIdle.Name = "BtnOkIdle";
            this.BtnOkIdle.Size = new System.Drawing.Size(80, 30);
            this.BtnOkIdle.TabIndex = 25;
            this.BtnOkIdle.Text = "&Ok";
            this.BtnOkIdle.UseVisualStyleBackColor = false;
            this.BtnOkIdle.Click += new System.EventHandler(this.BtnOkIdle_Click);
            // 
            // TxtIdle
            // 
            this.TxtIdle.BackColor = System.Drawing.Color.LightGray;
            this.TxtIdle.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtIdle.Enabled = false;
            this.TxtIdle.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtIdle.Location = new System.Drawing.Point(300, 33);
            this.TxtIdle.Name = "TxtIdle";
            this.TxtIdle.Size = new System.Drawing.Size(79, 23);
            this.TxtIdle.TabIndex = 24;
            this.TxtIdle.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label3.Location = new System.Drawing.Point(176, 38);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(121, 15);
            this.label3.TabIndex = 24;
            this.label3.Text = "Machine Idle Hours :";
            // 
            // GrdReason
            // 
            this.GrdReason.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdReason.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdReason.ColumnHeadersHeight = 30;
            this.GrdReason.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdReason.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column21,
            this.Column23,
            this.Column26});
            this.GrdReason.GridColor = System.Drawing.Color.Black;
            this.GrdReason.Location = new System.Drawing.Point(16, 78);
            this.GrdReason.Name = "GrdReason";
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdReason.RowHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdReason.RowHeadersWidth = 70;
            this.GrdReason.Size = new System.Drawing.Size(501, 158);
            this.GrdReason.TabIndex = 0;
            this.GrdReason.DoubleClick += new System.EventHandler(this.GrdReason_DoubleClick);
            this.GrdReason.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdReason_KeyDown);
            this.GrdReason.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdReason_KeyPress);
            // 
            // Column21
            // 
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.Column21.DefaultCellStyle = dataGridViewCellStyle2;
            this.Column21.HeaderText = "Reason Code";
            this.Column21.Name = "Column21";
            this.Column21.ReadOnly = true;
            this.Column21.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column21.Width = 150;
            // 
            // Column23
            // 
            dataGridViewCellStyle3.BackColor = System.Drawing.Color.LightGray;
            dataGridViewCellStyle3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.Column23.DefaultCellStyle = dataGridViewCellStyle3;
            this.Column23.HeaderText = "Reason Name";
            this.Column23.Name = "Column23";
            this.Column23.ReadOnly = true;
            this.Column23.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column23.Width = 175;
            // 
            // Column26
            // 
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle4.ForeColor = System.Drawing.SystemColors.ControlText;
            dataGridViewCellStyle4.Format = "F2";
            this.Column26.DefaultCellStyle = dataGridViewCellStyle4;
            this.Column26.HeaderText = "Hours";
            this.Column26.Name = "Column26";
            this.Column26.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column26.Width = 75;
            // 
            // FlexPackingSlipNew
            // 
            this.FlexPackingSlipNew.ColumnInfo = "0,0,0,0,0,100,Columns:";
            this.FlexPackingSlipNew.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexPackingSlipNew.Location = new System.Drawing.Point(6, 104);
            this.FlexPackingSlipNew.Name = "FlexPackingSlipNew";
            this.FlexPackingSlipNew.Rows.Count = 0;
            this.FlexPackingSlipNew.Rows.DefaultSize = 20;
            this.FlexPackingSlipNew.Rows.Fixed = 0;
            this.FlexPackingSlipNew.Size = new System.Drawing.Size(1161, 328);
            this.FlexPackingSlipNew.StyleInfo = resources.GetString("FlexPackingSlipNew.StyleInfo");
            this.FlexPackingSlipNew.TabIndex = 348;
            this.FlexPackingSlipNew.Click += new System.EventHandler(this.FlexPackingSlipNew_Click_1);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.Red;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Cursor = System.Windows.Forms.Cursors.Default;
            this.BtnProcess.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(808, 37);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(4);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.BtnProcess.Size = new System.Drawing.Size(139, 30);
            this.BtnProcess.TabIndex = 6;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BackColor = System.Drawing.Color.White;
            this.TxtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDate.Enabled = false;
            this.TxtFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDate.Location = new System.Drawing.Point(626, 39);
            this.TxtFromDate.Margin = new System.Windows.Forms.Padding(4);
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.ReadOnly = true;
            this.TxtFromDate.Size = new System.Drawing.Size(80, 21);
            this.TxtFromDate.TabIndex = 347;
            this.TxtFromDate.Tag = "";
            this.TxtFromDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDate_KeyPress);
            // 
            // DtPFrom
            // 
            this.DtPFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DtPFrom.Location = new System.Drawing.Point(704, 39);
            this.DtPFrom.Margin = new System.Windows.Forms.Padding(4);
            this.DtPFrom.Name = "DtPFrom";
            this.DtPFrom.Size = new System.Drawing.Size(19, 21);
            this.DtPFrom.TabIndex = 345;
            this.DtPFrom.Value = new System.DateTime(2019, 9, 11, 0, 0, 0, 0);
            this.DtPFrom.ValueChanged += new System.EventHandler(this.DtPFrom_ValueChanged);
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.Location = new System.Drawing.Point(584, 41);
            this.label13.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(39, 15);
            this.label13.TabIndex = 346;
            this.label13.Text = "Date :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(483, 71);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(58, 15);
            this.label5.TabIndex = 331;
            this.label5.Text = "Press F1 ";
            this.label5.Visible = false;
            // 
            // TxtPlanDt
            // 
            this.TxtPlanDt.BackColor = System.Drawing.Color.LightGray;
            this.TxtPlanDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPlanDt.Enabled = false;
            this.TxtPlanDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPlanDt.Location = new System.Drawing.Point(277, 68);
            this.TxtPlanDt.Name = "TxtPlanDt";
            this.TxtPlanDt.ReadOnly = true;
            this.TxtPlanDt.Size = new System.Drawing.Size(199, 21);
            this.TxtPlanDt.TabIndex = 329;
            this.TxtPlanDt.Visible = false;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(49, 70);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(93, 15);
            this.label6.TabIndex = 330;
            this.label6.Text = "Machine Code :";
            this.label6.Visible = false;
            // 
            // TxtDespatchPlanNo
            // 
            this.TxtDespatchPlanNo.BackColor = System.Drawing.Color.White;
            this.TxtDespatchPlanNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDespatchPlanNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDespatchPlanNo.Location = new System.Drawing.Point(146, 68);
            this.TxtDespatchPlanNo.Name = "TxtDespatchPlanNo";
            this.TxtDespatchPlanNo.ReadOnly = true;
            this.TxtDespatchPlanNo.Size = new System.Drawing.Size(132, 21);
            this.TxtDespatchPlanNo.TabIndex = 328;
            this.TxtDespatchPlanNo.Tag = "";
            this.TxtDespatchPlanNo.Visible = false;
            this.TxtDespatchPlanNo.DoubleClick += new System.EventHandler(this.TxtDespatchPlanNo_DoubleClick);
            this.TxtDespatchPlanNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDespatchPlanNo_KeyDown);
            this.TxtDespatchPlanNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDespatchPlanNo_KeyPress);
            // 
            // label2
            // 
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(516, 14);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(10, 11);
            this.label2.TabIndex = 327;
            this.label2.Text = "*";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(463, 10);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(58, 15);
            this.label1.TabIndex = 326;
            this.label1.Text = "Press F1 ";
            this.label1.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(225, 8);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(231, 21);
            this.TxtLocationName.TabIndex = 30;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(77, 11);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(66, 15);
            this.label4.TabIndex = 324;
            this.label4.Text = "Location   :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(146, 8);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(80, 21);
            this.TxtLocationCode.TabIndex = 0;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // LblMand
            // 
            this.LblMand.AutoSize = true;
            this.LblMand.BackColor = System.Drawing.Color.Transparent;
            this.LblMand.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblMand.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMand.ForeColor = System.Drawing.Color.Blue;
            this.LblMand.Location = new System.Drawing.Point(696, 449);
            this.LblMand.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblMand.Name = "LblMand";
            this.LblMand.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblMand.Size = new System.Drawing.Size(109, 15);
            this.LblMand.TabIndex = 61;
            this.LblMand.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(613, 442);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 5;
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
            this.BtnSubmit.Location = new System.Drawing.Point(534, 442);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 4;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblGrdF1Help2
            // 
            this.LblGrdF1Help2.AutoSize = true;
            this.LblGrdF1Help2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGrdF1Help2.ForeColor = System.Drawing.Color.Blue;
            this.LblGrdF1Help2.Location = new System.Drawing.Point(100, 111);
            this.LblGrdF1Help2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblGrdF1Help2.Name = "LblGrdF1Help2";
            this.LblGrdF1Help2.Size = new System.Drawing.Size(58, 15);
            this.LblGrdF1Help2.TabIndex = 34;
            this.LblGrdF1Help2.Text = "Press F1 ";
            this.LblGrdF1Help2.Visible = false;
            // 
            // LblF2DelRow
            // 
            this.LblF2DelRow.AutoSize = true;
            this.LblF2DelRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF2DelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblF2DelRow.Location = new System.Drawing.Point(718, 106);
            this.LblF2DelRow.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblF2DelRow.Name = "LblF2DelRow";
            this.LblF2DelRow.Size = new System.Drawing.Size(139, 15);
            this.LblF2DelRow.TabIndex = 27;
            this.LblF2DelRow.Text = "Press F2 To Delete Row";
            this.LblF2DelRow.Visible = false;
            // 
            // LblF3RowIns
            // 
            this.LblF3RowIns.AutoSize = true;
            this.LblF3RowIns.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF3RowIns.ForeColor = System.Drawing.Color.Blue;
            this.LblF3RowIns.Location = new System.Drawing.Point(405, 107);
            this.LblF3RowIns.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblF3RowIns.Name = "LblF3RowIns";
            this.LblF3RowIns.Size = new System.Drawing.Size(133, 15);
            this.LblF3RowIns.TabIndex = 38;
            this.LblF3RowIns.Text = "Press F3 To Insert Row";
            this.LblF3RowIns.Visible = false;
            // 
            // LblPurIntNo
            // 
            this.LblPurIntNo.AutoSize = true;
            this.LblPurIntNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPurIntNo.Location = new System.Drawing.Point(78, 41);
            this.LblPurIntNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblPurIntNo.Name = "LblPurIntNo";
            this.LblPurIntNo.Size = new System.Drawing.Size(65, 15);
            this.LblPurIntNo.TabIndex = 16;
            this.LblPurIntNo.Text = "Entry No   :";
            // 
            // txtPurIndNo
            // 
            this.txtPurIndNo.BackColor = System.Drawing.Color.LightGray;
            this.txtPurIndNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtPurIndNo.Enabled = false;
            this.txtPurIndNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtPurIndNo.Location = new System.Drawing.Point(146, 39);
            this.txtPurIndNo.Margin = new System.Windows.Forms.Padding(4);
            this.txtPurIndNo.Name = "txtPurIndNo";
            this.txtPurIndNo.ReadOnly = true;
            this.txtPurIndNo.Size = new System.Drawing.Size(73, 21);
            this.txtPurIndNo.TabIndex = 32;
            this.txtPurIndNo.Tag = "";
            // 
            // txtAccyr
            // 
            this.txtAccyr.BackColor = System.Drawing.Color.LightGray;
            this.txtAccyr.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtAccyr.Enabled = false;
            this.txtAccyr.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtAccyr.Location = new System.Drawing.Point(218, 39);
            this.txtAccyr.Margin = new System.Windows.Forms.Padding(4);
            this.txtAccyr.Name = "txtAccyr";
            this.txtAccyr.ReadOnly = true;
            this.txtAccyr.Size = new System.Drawing.Size(88, 21);
            this.txtAccyr.TabIndex = 22;
            // 
            // txtDt
            // 
            this.txtDt.BackColor = System.Drawing.Color.LightGray;
            this.txtDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtDt.Enabled = false;
            this.txtDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtDt.Location = new System.Drawing.Point(396, 39);
            this.txtDt.Margin = new System.Windows.Forms.Padding(4);
            this.txtDt.Name = "txtDt";
            this.txtDt.ReadOnly = true;
            this.txtDt.Size = new System.Drawing.Size(80, 21);
            this.txtDt.TabIndex = 24;
            this.txtDt.Tag = "";
            // 
            // DTP1
            // 
            this.DTP1.Enabled = false;
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP1.Location = new System.Drawing.Point(474, 39);
            this.DTP1.Margin = new System.Windows.Forms.Padding(4);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(19, 21);
            this.DTP1.TabIndex = 3;
            this.DTP1.Value = new System.DateTime(2011, 10, 21, 0, 0, 0, 0);
            // 
            // LblPurIntDate
            // 
            this.LblPurIntDate.AutoSize = true;
            this.LblPurIntDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPurIntDate.Location = new System.Drawing.Point(319, 39);
            this.LblPurIntDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblPurIntDate.Name = "LblPurIntDate";
            this.LblPurIntDate.Size = new System.Drawing.Size(69, 15);
            this.LblPurIntDate.TabIndex = 23;
            this.LblPurIntDate.Text = "Entry Date :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.FlexGrdEPackingS);
            this.Edit.Controls.Add(this.TxtSPackingNo);
            this.Edit.Controls.Add(this.LblPurIndNo);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1165, 480);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(620, 41);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(84, 30);
            this.BtnShowAll.TabIndex = 6;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FlexGrdEPackingS
            // 
            this.FlexGrdEPackingS.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.FlexGrdEPackingS.ColumnInfo = resources.GetString("FlexGrdEPackingS.ColumnInfo");
            this.FlexGrdEPackingS.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexGrdEPackingS.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlexGrdEPackingS.Location = new System.Drawing.Point(131, 99);
            this.FlexGrdEPackingS.Name = "FlexGrdEPackingS";
            this.FlexGrdEPackingS.Rows.Count = 2;
            this.FlexGrdEPackingS.Rows.DefaultSize = 20;
            this.FlexGrdEPackingS.ShowCursor = true;
            this.FlexGrdEPackingS.Size = new System.Drawing.Size(771, 350);
            this.FlexGrdEPackingS.StyleInfo = resources.GetString("FlexGrdEPackingS.StyleInfo");
            this.FlexGrdEPackingS.TabIndex = 340;
            this.FlexGrdEPackingS.TabStop = false;
            this.FlexGrdEPackingS.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlexGrdPurIndNo_MouseClick);
            // 
            // TxtSPackingNo
            // 
            this.TxtSPackingNo.BackColor = System.Drawing.Color.White;
            this.TxtSPackingNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSPackingNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSPackingNo.Location = new System.Drawing.Point(355, 41);
            this.TxtSPackingNo.Name = "TxtSPackingNo";
            this.TxtSPackingNo.Size = new System.Drawing.Size(227, 23);
            this.TxtSPackingNo.TabIndex = 1;
            this.TxtSPackingNo.Tag = "";
            this.TxtSPackingNo.TextChanged += new System.EventHandler(this.TxtSPackingSlipNo_TextChanged);
            this.TxtSPackingNo.DoubleClick += new System.EventHandler(this.TxtSPackingSlipNo_DoubleClick);
            this.TxtSPackingNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSPackingSlipNo_KeyDown);
            this.TxtSPackingNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSPackingNo_KeyPress);
            // 
            // LblPurIndNo
            // 
            this.LblPurIndNo.AutoSize = true;
            this.LblPurIndNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblPurIndNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPurIndNo.Location = new System.Drawing.Point(290, 43);
            this.LblPurIndNo.Name = "LblPurIndNo";
            this.LblPurIndNo.Size = new System.Drawing.Size(59, 15);
            this.LblPurIndNo.TabIndex = 27;
            this.LblPurIndNo.Text = "Entry No :";
            // 
            // FrmMachineWorkingHours
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1174, 508);
            this.Controls.Add(this.TblCtrlPurIndNote);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMachineWorkingHours";
            this.Tag = "MachineHours";
            this.Text = "Machine Hours";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmPackingListNew_FormClosing);
            this.Load += new System.EventHandler(this.FrmPackingListNew_Load);
            this.TblCtrlPurIndNote.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.GrpIdle.ResumeLayout(false);
            this.GrpIdle.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdReason)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlexPackingSlipNew)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexGrdEPackingS)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TblCtrlPurIndNote;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtLocationCode;
        public System.Windows.Forms.Label LblMand;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblGrdF1Help2;
        private System.Windows.Forms.Label LblF2DelRow;
        private System.Windows.Forms.Label LblF3RowIns;
        private System.Windows.Forms.Label LblPurIntNo;
        private System.Windows.Forms.TextBox txtPurIndNo;
        private System.Windows.Forms.TextBox txtAccyr;
        private System.Windows.Forms.TextBox txtDt;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblPurIntDate;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TextBox TxtSPackingNo;
        private System.Windows.Forms.Label LblPurIndNo;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexGrdEPackingS;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtPlanDt;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtDespatchPlanNo;
        private System.Windows.Forms.TextBox TxtFromDate;
        private System.Windows.Forms.DateTimePicker DtPFrom;
        private System.Windows.Forms.Label label13;
        public System.Windows.Forms.Button BtnProcess;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexPackingSlipNew;
        private System.Windows.Forms.GroupBox GrpIdle;
        private System.Windows.Forms.Label label18;
        private System.Windows.Forms.Label LblReDelRow;
        private System.Windows.Forms.Label lblhelp4;
        private System.Windows.Forms.Button BtnCancelIdle;
        private System.Windows.Forms.Button BtnOkIdle;
        private System.Windows.Forms.TextBox TxtIdle;
        private System.Windows.Forms.Label label3;
        private DataGridViewEx GrdReason;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column21;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column23;
        private TimeFormat.TimeFormatColumn Column26;
    }
}