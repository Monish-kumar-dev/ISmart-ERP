namespace SWOT_MFG
{
    partial class FrmSalesStructue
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSalesStructue));
            this.LblSuppCode = new System.Windows.Forms.Label();
            this.txtSalesStrNo = new System.Windows.Forms.TextBox();
            this.lbls1 = new System.Windows.Forms.Label();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.LblRowIns = new System.Windows.Forms.Label();
            this.TbCtrlSuppMatMap = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.label1 = new System.Windows.Forms.Label();
            this.CmbState = new System.Windows.Forms.ComboBox();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.GrpRev = new System.Windows.Forms.GroupBox();
            this.lblEffectiveDt = new System.Windows.Forms.Label();
            this.TxtRevisionNo = new System.Windows.Forms.TextBox();
            this.ChkRevision = new System.Windows.Forms.CheckBox();
            this.LblRevisionNo = new System.Windows.Forms.Label();
            this.TxtRevisionDate = new System.Windows.Forms.TextBox();
            this.FlxGrdSalesStr = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblMantory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblDepartmentCode = new System.Windows.Forms.Label();
            this.TxtInc = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.CmbPageSize = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.Page = new System.Windows.Forms.Label();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnGo = new System.Windows.Forms.Button();
            this.TxtPageNo = new System.Windows.Forms.TextBox();
            this.lblPageDesc = new System.Windows.Forms.Label();
            this.Filter = new System.Windows.Forms.GroupBox();
            this.button1 = new System.Windows.Forms.Button();
            this.TxtSSalesstructNo = new System.Windows.Forms.TextBox();
            this.LblHelp2 = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSSupplierCode = new System.Windows.Forms.Label();
            this.FlxGrdEditSalesStr = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TbCtrlSuppMatMap.SuspendLayout();
            this.Add.SuspendLayout();
            this.GrpRev.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSalesStr)).BeginInit();
            this.Edit.SuspendLayout();
            this.groupBox4.SuspendLayout();
            this.Filter.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdEditSalesStr)).BeginInit();
            this.SuspendLayout();
            // 
            // LblSuppCode
            // 
            this.LblSuppCode.AutoSize = true;
            this.LblSuppCode.BackColor = System.Drawing.Color.Transparent;
            this.LblSuppCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblSuppCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSuppCode.ForeColor = System.Drawing.Color.Black;
            this.LblSuppCode.Location = new System.Drawing.Point(15, 17);
            this.LblSuppCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSuppCode.Name = "LblSuppCode";
            this.LblSuppCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblSuppCode.Size = new System.Drawing.Size(113, 15);
            this.LblSuppCode.TabIndex = 8;
            this.LblSuppCode.Text = "Sales Structure No :";
            // 
            // txtSalesStrNo
            // 
            this.txtSalesStrNo.AcceptsReturn = true;
            this.txtSalesStrNo.BackColor = System.Drawing.Color.LightGray;
            this.txtSalesStrNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSalesStrNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtSalesStrNo.Enabled = false;
            this.txtSalesStrNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSalesStrNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtSalesStrNo.Location = new System.Drawing.Point(141, 14);
            this.txtSalesStrNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtSalesStrNo.MaxLength = 25;
            this.txtSalesStrNo.Name = "txtSalesStrNo";
            this.txtSalesStrNo.ReadOnly = true;
            this.txtSalesStrNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtSalesStrNo.Size = new System.Drawing.Size(110, 23);
            this.txtSalesStrNo.TabIndex = 1;
            this.txtSalesStrNo.TabStop = false;
            this.txtSalesStrNo.Tag = "";
            this.txtSalesStrNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtMainItemCode_KeyDown);
            // 
            // lbls1
            // 
            this.lbls1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.lbls1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls1.ForeColor = System.Drawing.Color.Blue;
            this.lbls1.Location = new System.Drawing.Point(110, 19);
            this.lbls1.Name = "lbls1";
            this.lbls1.Size = new System.Drawing.Size(10, 11);
            this.lbls1.TabIndex = 9;
            this.lbls1.Text = "*";
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.BackColor = System.Drawing.Color.Transparent;
            this.LblDelRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(682, 89);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(131, 15);
            this.LblDelRow.TabIndex = 15;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            this.LblDelRow.Visible = false;
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.BackColor = System.Drawing.Color.Transparent;
            this.LblHelp1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(81, 89);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(56, 15);
            this.LblHelp1.TabIndex = 14;
            this.LblHelp1.Text = "Press F1 ";
            this.LblHelp1.Visible = false;
            // 
            // LblRowIns
            // 
            this.LblRowIns.AutoSize = true;
            this.LblRowIns.BackColor = System.Drawing.Color.Transparent;
            this.LblRowIns.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowIns.ForeColor = System.Drawing.Color.Blue;
            this.LblRowIns.Location = new System.Drawing.Point(365, 88);
            this.LblRowIns.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblRowIns.Name = "LblRowIns";
            this.LblRowIns.Size = new System.Drawing.Size(129, 15);
            this.LblRowIns.TabIndex = 260;
            this.LblRowIns.Text = "Press F3 To Insert Row";
            this.LblRowIns.Visible = false;
            // 
            // TbCtrlSuppMatMap
            // 
            this.TbCtrlSuppMatMap.Controls.Add(this.Add);
            this.TbCtrlSuppMatMap.Controls.Add(this.Edit);
            this.TbCtrlSuppMatMap.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlSuppMatMap.Location = new System.Drawing.Point(2, 2);
            this.TbCtrlSuppMatMap.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TbCtrlSuppMatMap.Name = "TbCtrlSuppMatMap";
            this.TbCtrlSuppMatMap.SelectedIndex = 0;
            this.TbCtrlSuppMatMap.Size = new System.Drawing.Size(1070, 444);
            this.TbCtrlSuppMatMap.TabIndex = 0;
            this.TbCtrlSuppMatMap.SelectedIndexChanged += new System.EventHandler(this.TbCtrlSuppMatMap_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.CmbState);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.GrpRev);
            this.Add.Controls.Add(this.FlxGrdSalesStr);
            this.Add.Controls.Add(this.LblMantory);
            this.Add.Controls.Add(this.LblRowIns);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblSuppCode);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Controls.Add(this.LblDelRow);
            this.Add.Controls.Add(this.lbls1);
            this.Add.Controls.Add(this.txtSalesStrNo);
            this.Add.Controls.Add(this.LblDepartmentCode);
            this.Add.Controls.Add(this.TxtInc);
            this.Add.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(1062, 416);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.Click += new System.EventHandler(this.Add_Click);
            // 
            // label1
            // 
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(125, 49);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(10, 11);
            this.label1.TabIndex = 272;
            this.label1.Text = "*";
            // 
            // CmbState
            // 
            this.CmbState.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbState.FormattingEnabled = true;
            this.CmbState.Location = new System.Drawing.Point(140, 42);
            this.CmbState.Name = "CmbState";
            this.CmbState.Size = new System.Drawing.Size(162, 23);
            this.CmbState.TabIndex = 0;
            this.CmbState.Tag = "S State";
            this.CmbState.Enter += new System.EventHandler(this.CmbState_Enter);
            this.CmbState.MouseHover += new System.EventHandler(this.CmbState_MouseHover);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(603, 471);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(113, 15);
            this.LblMandatory.TabIndex = 269;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // GrpRev
            // 
            this.GrpRev.Controls.Add(this.lblEffectiveDt);
            this.GrpRev.Controls.Add(this.TxtRevisionNo);
            this.GrpRev.Controls.Add(this.ChkRevision);
            this.GrpRev.Controls.Add(this.LblRevisionNo);
            this.GrpRev.Controls.Add(this.TxtRevisionDate);
            this.GrpRev.Location = new System.Drawing.Point(496, 5);
            this.GrpRev.Name = "GrpRev";
            this.GrpRev.Size = new System.Drawing.Size(285, 70);
            this.GrpRev.TabIndex = 2;
            this.GrpRev.TabStop = false;
            // 
            // lblEffectiveDt
            // 
            this.lblEffectiveDt.AutoSize = true;
            this.lblEffectiveDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblEffectiveDt.Location = new System.Drawing.Point(82, 43);
            this.lblEffectiveDt.Name = "lblEffectiveDt";
            this.lblEffectiveDt.Size = new System.Drawing.Size(87, 15);
            this.lblEffectiveDt.TabIndex = 267;
            this.lblEffectiveDt.Text = "Effective Date :";
            this.lblEffectiveDt.Visible = false;
            // 
            // TxtRevisionNo
            // 
            this.TxtRevisionNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtRevisionNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRevisionNo.Enabled = false;
            this.TxtRevisionNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRevisionNo.Location = new System.Drawing.Point(173, 14);
            this.TxtRevisionNo.Name = "TxtRevisionNo";
            this.TxtRevisionNo.ReadOnly = true;
            this.TxtRevisionNo.Size = new System.Drawing.Size(91, 21);
            this.TxtRevisionNo.TabIndex = 4;
            this.TxtRevisionNo.Tag = " ";
            this.TxtRevisionNo.Visible = false;
            // 
            // ChkRevision
            // 
            this.ChkRevision.AutoSize = true;
            this.ChkRevision.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkRevision.Location = new System.Drawing.Point(8, 16);
            this.ChkRevision.Name = "ChkRevision";
            this.ChkRevision.Size = new System.Drawing.Size(73, 19);
            this.ChkRevision.TabIndex = 3;
            this.ChkRevision.Text = "Revision";
            this.ChkRevision.UseVisualStyleBackColor = true;
            this.ChkRevision.Visible = false;
            this.ChkRevision.CheckedChanged += new System.EventHandler(this.ChkRevision_CheckedChanged);
            // 
            // LblRevisionNo
            // 
            this.LblRevisionNo.AutoSize = true;
            this.LblRevisionNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRevisionNo.Location = new System.Drawing.Point(90, 15);
            this.LblRevisionNo.Name = "LblRevisionNo";
            this.LblRevisionNo.Size = new System.Drawing.Size(79, 15);
            this.LblRevisionNo.TabIndex = 266;
            this.LblRevisionNo.Text = "Revision No :";
            this.LblRevisionNo.Visible = false;
            // 
            // TxtRevisionDate
            // 
            this.TxtRevisionDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtRevisionDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRevisionDate.Enabled = false;
            this.TxtRevisionDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRevisionDate.Location = new System.Drawing.Point(173, 41);
            this.TxtRevisionDate.MaxLength = 10;
            this.TxtRevisionDate.Name = "TxtRevisionDate";
            this.TxtRevisionDate.Size = new System.Drawing.Size(91, 21);
            this.TxtRevisionDate.TabIndex = 265;
            this.TxtRevisionDate.TabStop = false;
            this.TxtRevisionDate.Visible = false;
            // 
            // FlxGrdSalesStr
            // 
            this.FlxGrdSalesStr.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.FlxGrdSalesStr.ColumnInfo = resources.GetString("FlxGrdSalesStr.ColumnInfo");
            this.FlxGrdSalesStr.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdSalesStr.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxGrdSalesStr.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlxGrdSalesStr.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdSalesStr.Location = new System.Drawing.Point(6, 106);
            this.FlxGrdSalesStr.MinimumSize = new System.Drawing.Size(400, 50);
            this.FlxGrdSalesStr.Name = "FlxGrdSalesStr";
            this.FlxGrdSalesStr.Rows.Count = 2;
            this.FlxGrdSalesStr.Rows.DefaultSize = 20;
            this.FlxGrdSalesStr.ShowCursor = true;
            this.FlxGrdSalesStr.Size = new System.Drawing.Size(1049, 250);
            this.FlxGrdSalesStr.StyleInfo = resources.GetString("FlxGrdSalesStr.StyleInfo");
            this.FlxGrdSalesStr.TabIndex = 1;
            this.FlxGrdSalesStr.Tag = "SSSSSOOO";
            this.FlxGrdSalesStr.LeaveCell += new System.EventHandler(this.FlxGrdSalesStr_LeaveCell);
            this.FlxGrdSalesStr.BeforeEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxGrdSalesStr_BeforeEdit);
            this.FlxGrdSalesStr.AfterEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxGrdSalesStr_AfterEdit);
            this.FlxGrdSalesStr.CellChanged += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxGrdSalesStr_CellChanged);
            this.FlxGrdSalesStr.Click += new System.EventHandler(this.FlxGrdSalesStr_Click);
            this.FlxGrdSalesStr.Enter += new System.EventHandler(this.FlxGrdSalesStr_Enter);
            this.FlxGrdSalesStr.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxGrdSalesStr_KeyDown);
            this.FlxGrdSalesStr.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxGrdSalesStr_KeyPress);
            this.FlxGrdSalesStr.Leave += new System.EventHandler(this.FlxGrdSalesStr_Leave);
            this.FlxGrdSalesStr.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxGrdSalesStr_MouseClick);
            this.FlxGrdSalesStr.MouseDoubleClick += new System.Windows.Forms.MouseEventHandler(this.FlxGrdSalesStr_MouseDoubleClick);
            // 
            // LblMantory
            // 
            this.LblMantory.AutoSize = true;
            this.LblMantory.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblMantory.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMantory.ForeColor = System.Drawing.Color.Blue;
            this.LblMantory.Location = new System.Drawing.Point(751, 473);
            this.LblMantory.Name = "LblMantory";
            this.LblMantory.Size = new System.Drawing.Size(113, 15);
            this.LblMantory.TabIndex = 22;
            this.LblMantory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(532, 378);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 3;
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
            this.BtnSubmit.Location = new System.Drawing.Point(455, 378);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            this.BtnSubmit.MouseHover += new System.EventHandler(this.BtnSubmit_MouseHover);
            // 
            // LblDepartmentCode
            // 
            this.LblDepartmentCode.AutoSize = true;
            this.LblDepartmentCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDepartmentCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblDepartmentCode.Location = new System.Drawing.Point(86, 45);
            this.LblDepartmentCode.Name = "LblDepartmentCode";
            this.LblDepartmentCode.Size = new System.Drawing.Size(41, 15);
            this.LblDepartmentCode.TabIndex = 262;
            this.LblDepartmentCode.Text = "State :";
            // 
            // TxtInc
            // 
            this.TxtInc.AcceptsReturn = true;
            this.TxtInc.BackColor = System.Drawing.Color.LightGray;
            this.TxtInc.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInc.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtInc.Enabled = false;
            this.TxtInc.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInc.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtInc.Location = new System.Drawing.Point(177, 14);
            this.TxtInc.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtInc.MaxLength = 25;
            this.TxtInc.Name = "TxtInc";
            this.TxtInc.ReadOnly = true;
            this.TxtInc.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtInc.Size = new System.Drawing.Size(67, 23);
            this.TxtInc.TabIndex = 271;
            this.TxtInc.TabStop = false;
            this.TxtInc.Tag = "";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.CmbPageSize);
            this.Edit.Controls.Add(this.label3);
            this.Edit.Controls.Add(this.groupBox4);
            this.Edit.Controls.Add(this.Filter);
            this.Edit.Controls.Add(this.FlxGrdEditSalesStr);
            this.Edit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(1062, 416);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // CmbPageSize
            // 
            this.CmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPageSize.FormattingEnabled = true;
            this.CmbPageSize.Items.AddRange(new object[] {
            "10",
            "25",
            "50",
            "75",
            "100"});
            this.CmbPageSize.Location = new System.Drawing.Point(724, 360);
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.Size = new System.Drawing.Size(56, 23);
            this.CmbPageSize.TabIndex = 11;
            this.CmbPageSize.SelectedIndexChanged += new System.EventHandler(this.CmbPageSize_SelectedIndexChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(649, 364);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(60, 15);
            this.label3.TabIndex = 521;
            this.label3.Text = "PageSize :";
            // 
            // groupBox4
            // 
            this.groupBox4.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.groupBox4.Controls.Add(this.Page);
            this.groupBox4.Controls.Add(this.BtnPrevious);
            this.groupBox4.Controls.Add(this.BtnFirst);
            this.groupBox4.Controls.Add(this.BtnNext);
            this.groupBox4.Controls.Add(this.BtnLast);
            this.groupBox4.Controls.Add(this.BtnGo);
            this.groupBox4.Controls.Add(this.TxtPageNo);
            this.groupBox4.Controls.Add(this.lblPageDesc);
            this.groupBox4.Location = new System.Drawing.Point(45, 348);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(302, 45);
            this.groupBox4.TabIndex = 4;
            this.groupBox4.TabStop = false;
            this.groupBox4.Enter += new System.EventHandler(this.groupBox4_Enter);
            // 
            // Page
            // 
            this.Page.AutoSize = true;
            this.Page.Location = new System.Drawing.Point(180, 22);
            this.Page.Name = "Page";
            this.Page.Size = new System.Drawing.Size(11, 15);
            this.Page.TabIndex = 17;
            this.Page.Text = "l";
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.Location = new System.Drawing.Point(5, 17);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(25, 20);
            this.BtnPrevious.TabIndex = 5;
            this.BtnPrevious.Text = "<<";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // BtnFirst
            // 
            this.BtnFirst.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnFirst.Location = new System.Drawing.Point(33, 17);
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.Size = new System.Drawing.Size(25, 20);
            this.BtnFirst.TabIndex = 6;
            this.BtnFirst.Text = "<";
            this.BtnFirst.UseVisualStyleBackColor = true;
            this.BtnFirst.Click += new System.EventHandler(this.BtnFirst_Click);
            // 
            // BtnNext
            // 
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.Location = new System.Drawing.Point(62, 17);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(25, 20);
            this.BtnNext.TabIndex = 7;
            this.BtnNext.Text = ">";
            this.BtnNext.UseVisualStyleBackColor = true;
            this.BtnNext.Click += new System.EventHandler(this.BtnNext_Click);
            // 
            // BtnLast
            // 
            this.BtnLast.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLast.Location = new System.Drawing.Point(90, 17);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(25, 20);
            this.BtnLast.TabIndex = 8;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnGo
            // 
            this.BtnGo.Location = new System.Drawing.Point(256, 16);
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.Size = new System.Drawing.Size(37, 23);
            this.BtnGo.TabIndex = 10;
            this.BtnGo.Text = "Go";
            this.BtnGo.UseVisualStyleBackColor = true;
            this.BtnGo.Click += new System.EventHandler(this.BtnGo_Click);
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPageNo.Location = new System.Drawing.Point(122, 17);
            this.TxtPageNo.MaxLength = 4;
            this.TxtPageNo.Multiline = true;
            this.TxtPageNo.Name = "TxtPageNo";
            this.TxtPageNo.Size = new System.Drawing.Size(46, 21);
            this.TxtPageNo.TabIndex = 9;
            this.TxtPageNo.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            this.TxtPageNo.TextChanged += new System.EventHandler(this.TxtPageNo_TextChanged);
            this.TxtPageNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPageNo_KeyPress);
            this.TxtPageNo.Validated += new System.EventHandler(this.TxtPageNo_Validated);
            // 
            // lblPageDesc
            // 
            this.lblPageDesc.AutoSize = true;
            this.lblPageDesc.Location = new System.Drawing.Point(153, 6);
            this.lblPageDesc.Name = "lblPageDesc";
            this.lblPageDesc.Size = new System.Drawing.Size(0, 15);
            this.lblPageDesc.TabIndex = 14;
            // 
            // Filter
            // 
            this.Filter.Controls.Add(this.button1);
            this.Filter.Controls.Add(this.TxtSSalesstructNo);
            this.Filter.Controls.Add(this.LblHelp2);
            this.Filter.Controls.Add(this.BtnShowAll);
            this.Filter.Controls.Add(this.LblSSupplierCode);
            this.Filter.Location = new System.Drawing.Point(45, 6);
            this.Filter.Name = "Filter";
            this.Filter.Size = new System.Drawing.Size(732, 60);
            this.Filter.TabIndex = 0;
            this.Filter.TabStop = false;
            this.Filter.Text = "Filter";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(532, 24);
            this.button1.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 2;
            this.button1.Text = "&Get";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // TxtSSalesstructNo
            // 
            this.TxtSSalesstructNo.AcceptsReturn = true;
            this.TxtSSalesstructNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSSalesstructNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSSalesstructNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSSalesstructNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSSalesstructNo.ForeColor = System.Drawing.Color.Black;
            this.TxtSSalesstructNo.Location = new System.Drawing.Point(166, 25);
            this.TxtSSalesstructNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtSSalesstructNo.MaxLength = 50;
            this.TxtSSalesstructNo.Name = "TxtSSalesstructNo";
            this.TxtSSalesstructNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSSalesstructNo.Size = new System.Drawing.Size(166, 23);
            this.TxtSSalesstructNo.TabIndex = 1;
            this.TxtSSalesstructNo.DoubleClick += new System.EventHandler(this.TxtSSupplierCode_DoubleClick);
            this.TxtSSalesstructNo.Enter += new System.EventHandler(this.TxtSSupplierCode_Enter);
            this.TxtSSalesstructNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSSupplierCode_KeyDown);
            this.TxtSSalesstructNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSSupplierCode_KeyPress);
            this.TxtSSalesstructNo.Leave += new System.EventHandler(this.TxtSSupplierCode_Leave);
            // 
            // LblHelp2
            // 
            this.LblHelp2.AutoSize = true;
            this.LblHelp2.BackColor = System.Drawing.Color.Transparent;
            this.LblHelp2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp2.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp2.Location = new System.Drawing.Point(345, 29);
            this.LblHelp2.Name = "LblHelp2";
            this.LblHelp2.Size = new System.Drawing.Size(56, 15);
            this.LblHelp2.TabIndex = 28;
            this.LblHelp2.Text = "Press F1 ";
            this.LblHelp2.Visible = false;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(610, 24);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 3;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSSupplierCode
            // 
            this.LblSSupplierCode.AutoSize = true;
            this.LblSSupplierCode.BackColor = System.Drawing.Color.Transparent;
            this.LblSSupplierCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblSSupplierCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSSupplierCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSSupplierCode.Location = new System.Drawing.Point(44, 30);
            this.LblSSupplierCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSSupplierCode.Name = "LblSSupplierCode";
            this.LblSSupplierCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblSSupplierCode.Size = new System.Drawing.Size(113, 15);
            this.LblSSupplierCode.TabIndex = 29;
            this.LblSSupplierCode.Text = "Sales Structure No :";
            // 
            // FlxGrdEditSalesStr
            // 
            this.FlxGrdEditSalesStr.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlxGrdEditSalesStr.AutoResize = true;
            this.FlxGrdEditSalesStr.ColumnInfo = resources.GetString("FlxGrdEditSalesStr.ColumnInfo");
            this.FlxGrdEditSalesStr.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdEditSalesStr.Location = new System.Drawing.Point(45, 69);
            this.FlxGrdEditSalesStr.MinimumSize = new System.Drawing.Size(400, 50);
            this.FlxGrdEditSalesStr.Name = "FlxGrdEditSalesStr";
            this.FlxGrdEditSalesStr.Rows.Count = 2;
            this.FlxGrdEditSalesStr.Rows.DefaultSize = 20;
            this.FlxGrdEditSalesStr.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.FlxGrdEditSalesStr.Size = new System.Drawing.Size(735, 275);
            this.FlxGrdEditSalesStr.StyleInfo = resources.GetString("FlxGrdEditSalesStr.StyleInfo");
            this.FlxGrdEditSalesStr.TabIndex = 3;
            this.FlxGrdEditSalesStr.TabStop = false;
            this.FlxGrdEditSalesStr.Click += new System.EventHandler(this.FlxGrdEditSalesStr_Click);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Group Code";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Group Name";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 300;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "MaterialCode";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "MaterialName";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.HeaderText = "Rate";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            // 
            // dataGridViewTextBoxColumn6
            // 
            this.dataGridViewTextBoxColumn6.HeaderText = "UOM";
            this.dataGridViewTextBoxColumn6.Name = "dataGridViewTextBoxColumn6";
            // 
            // FrmSalesStructue
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1073, 449);
            this.Controls.Add(this.TbCtrlSuppMatMap);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.Black;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSalesStructue";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Sales Structure";
            this.Activated += new System.EventHandler(this.FrmSalesStructue_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmSalesStructue_FormClosing);
            this.Load += new System.EventHandler(this.FrmSalesStructue_Load);
            this.TbCtrlSuppMatMap.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.GrpRev.ResumeLayout(false);
            this.GrpRev.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSalesStr)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            this.groupBox4.ResumeLayout(false);
            this.groupBox4.PerformLayout();
            this.Filter.ResumeLayout(false);
            this.Filter.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdEditSalesStr)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        public System.Windows.Forms.TextBox txtSalesStrNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.Label lbls1;
        private System.Windows.Forms.Label LblDelRow;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblRowIns;
        private System.Windows.Forms.TabControl TbCtrlSuppMatMap;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label LblMantory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TabPage Edit;
        public System.Windows.Forms.TextBox TxtSSalesstructNo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblHelp2;
        private System.Windows.Forms.Label LblDepartmentCode;
        private System.Windows.Forms.TextBox TxtRevisionDate;
        private System.Windows.Forms.Label LblRevisionNo;
        private System.Windows.Forms.TextBox TxtRevisionNo;
        private System.Windows.Forms.CheckBox ChkRevision;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdEditSalesStr;
        public System.Windows.Forms.Label LblSuppCode;
        public System.Windows.Forms.Label LblSSupplierCode;
        private System.Windows.Forms.GroupBox Filter;
        private System.Windows.Forms.GroupBox GrpRev;
        private System.Windows.Forms.Label LblMandatory;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdSalesStr;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.ComboBox CmbState;
        private System.Windows.Forms.Label lblEffectiveDt;
        private System.Windows.Forms.ComboBox CmbPageSize;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.GroupBox groupBox4;
        private System.Windows.Forms.Label Page;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnGo;
        private System.Windows.Forms.TextBox TxtPageNo;
        private System.Windows.Forms.Label lblPageDesc;
        public System.Windows.Forms.TextBox TxtInc;
        private System.Windows.Forms.Label label1;
    }
}