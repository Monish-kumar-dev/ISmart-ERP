namespace SWOT_MFG
{
    partial class FrmEmpPayEleMap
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmEmpPayEleMap));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblElementCode = new System.Windows.Forms.Label();
            this.TxtElementCode = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblInsertRow = new System.Windows.Forms.Label();
            this.LblDeleteRow = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.TbCtrlEmpPayEleMap = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.lblS2 = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.txtvalue = new System.Windows.Forms.TextBox();
            this.chkdeduction = new System.Windows.Forms.CheckBox();
            this.chkmonthly = new System.Windows.Forms.CheckBox();
            this.chktotal = new System.Windows.Forms.CheckBox();
            this.chkAmount = new System.Windows.Forms.CheckBox();
            this.cmbmonth = new System.Windows.Forms.ComboBox();
            this.txtyear = new System.Windows.Forms.TextBox();
            this.lblMonYear = new System.Windows.Forms.Label();
            this.lbhelp = new System.Windows.Forms.Label();
            this.txtElementName = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrdEmpPayEleMap = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveDate = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.DayName = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.Column5 = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.Column6 = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewCheckBoxColumn();
            this.Column2 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Edit = new System.Windows.Forms.TabPage();
            this.CmbSMonth = new System.Windows.Forms.ComboBox();
            this.txtSYear = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.LblEleHlp = new System.Windows.Forms.Label();
            this.TxtSElementName = new System.Windows.Forms.TextBox();
            this.GrdSElementCode = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSElementCode = new System.Windows.Forms.Label();
            this.TxtSElementCode = new System.Windows.Forms.TextBox();
            this.Description = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.CalenderYear = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TbCtrlEmpPayEleMap.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEmpPayEleMap)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSElementCode)).BeginInit();
            this.SuspendLayout();
            // 
            // LblElementCode
            // 
            this.LblElementCode.AutoSize = true;
            this.LblElementCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblElementCode.Location = new System.Drawing.Point(15, 71);
            this.LblElementCode.Name = "LblElementCode";
            this.LblElementCode.Size = new System.Drawing.Size(102, 18);
            this.LblElementCode.TabIndex = 2;
            this.LblElementCode.Text = "Element Code :";
            // 
            // TxtElementCode
            // 
            this.TxtElementCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtElementCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtElementCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtElementCode.Location = new System.Drawing.Point(126, 68);
            this.TxtElementCode.MaxLength = 4;
            this.TxtElementCode.Name = "TxtElementCode";
            this.TxtElementCode.Size = new System.Drawing.Size(100, 26);
            this.TxtElementCode.TabIndex = 0;
            this.TxtElementCode.Tag = "S Element Code";
            this.TxtElementCode.DoubleClick += new System.EventHandler(this.TxtElementCode_DoubleClick);
            this.TxtElementCode.Enter += new System.EventHandler(this.TxtElementCode_Enter);
            this.TxtElementCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtElementCode_KeyDown);
            this.TxtElementCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtElementCode_KeyPress);
            this.TxtElementCode.Leave += new System.EventHandler(this.TxtElementCode_Leave);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(399, 70);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 3;
            this.LblS1.Text = "*";
            // 
            // LblInsertRow
            // 
            this.LblInsertRow.AutoSize = true;
            this.LblInsertRow.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsertRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsertRow.Location = new System.Drawing.Point(327, 164);
            this.LblInsertRow.Name = "LblInsertRow";
            this.LblInsertRow.Size = new System.Drawing.Size(150, 18);
            this.LblInsertRow.TabIndex = 6;
            this.LblInsertRow.Text = "Press F3 For Insert Row";
            this.LblInsertRow.Visible = false;
            // 
            // LblDeleteRow
            // 
            this.LblDeleteRow.AutoSize = true;
            this.LblDeleteRow.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeleteRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDeleteRow.Location = new System.Drawing.Point(706, 164);
            this.LblDeleteRow.Name = "LblDeleteRow";
            this.LblDeleteRow.Size = new System.Drawing.Size(156, 18);
            this.LblDeleteRow.TabIndex = 7;
            this.LblDeleteRow.Text = "Press F2 For Delete Row";
            this.LblDeleteRow.Visible = false;
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(69, 164);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(113, 18);
            this.LblHelp1.TabIndex = 5;
            this.LblHelp1.Text = "Press F1 For Help";
            this.LblHelp1.Visible = false;
            // 
            // TbCtrlEmpPayEleMap
            // 
            this.TbCtrlEmpPayEleMap.Controls.Add(this.Add);
            this.TbCtrlEmpPayEleMap.Controls.Add(this.Edit);
            this.TbCtrlEmpPayEleMap.Location = new System.Drawing.Point(1, 3);
            this.TbCtrlEmpPayEleMap.Name = "TbCtrlEmpPayEleMap";
            this.TbCtrlEmpPayEleMap.SelectedIndex = 0;
            this.TbCtrlEmpPayEleMap.Size = new System.Drawing.Size(885, 495);
            this.TbCtrlEmpPayEleMap.TabIndex = 2;
            this.TbCtrlEmpPayEleMap.SelectedIndexChanged += new System.EventHandler(this.TbCtrlLeaveCalender_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Add.Controls.Add(this.lblS2);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.txtvalue);
            this.Add.Controls.Add(this.chkdeduction);
            this.Add.Controls.Add(this.chkmonthly);
            this.Add.Controls.Add(this.chktotal);
            this.Add.Controls.Add(this.chkAmount);
            this.Add.Controls.Add(this.cmbmonth);
            this.Add.Controls.Add(this.txtyear);
            this.Add.Controls.Add(this.lblMonYear);
            this.Add.Controls.Add(this.lbhelp);
            this.Add.Controls.Add(this.txtElementName);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.LblInsertRow);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.LblDeleteRow);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Controls.Add(this.TxtElementCode);
            this.Add.Controls.Add(this.LblElementCode);
            this.Add.Controls.Add(this.GrdEmpPayEleMap);
            this.Add.Location = new System.Drawing.Point(4, 27);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(877, 464);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // lblS2
            // 
            this.lblS2.AutoSize = true;
            this.lblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblS2.ForeColor = System.Drawing.Color.Blue;
            this.lblS2.Location = new System.Drawing.Point(401, 30);
            this.lblS2.Name = "lblS2";
            this.lblS2.Size = new System.Drawing.Size(15, 18);
            this.lblS2.TabIndex = 26;
            this.lblS2.Text = "*";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(741, 110);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 25;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(553, 112);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(50, 18);
            this.label3.TabIndex = 24;
            this.label3.Text = "Value :";
            // 
            // txtvalue
            // 
            this.txtvalue.BackColor = System.Drawing.SystemColors.Window;
            this.txtvalue.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtvalue.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtvalue.Location = new System.Drawing.Point(616, 112);
            this.txtvalue.MaxLength = 4;
            this.txtvalue.Name = "txtvalue";
            this.txtvalue.Size = new System.Drawing.Size(100, 26);
            this.txtvalue.TabIndex = 23;
            this.txtvalue.Tag = "";
            // 
            // chkdeduction
            // 
            this.chkdeduction.AutoSize = true;
            this.chkdeduction.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chkdeduction.Location = new System.Drawing.Point(362, 112);
            this.chkdeduction.Name = "chkdeduction";
            this.chkdeduction.Size = new System.Drawing.Size(90, 22);
            this.chkdeduction.TabIndex = 22;
            this.chkdeduction.Text = "Deduction";
            this.chkdeduction.UseVisualStyleBackColor = true;
            // 
            // chkmonthly
            // 
            this.chkmonthly.AutoSize = true;
            this.chkmonthly.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chkmonthly.Location = new System.Drawing.Point(255, 112);
            this.chkmonthly.Name = "chkmonthly";
            this.chkmonthly.Size = new System.Drawing.Size(79, 22);
            this.chkmonthly.TabIndex = 21;
            this.chkmonthly.Text = "Monthly";
            this.chkmonthly.UseVisualStyleBackColor = true;
            // 
            // chktotal
            // 
            this.chktotal.AutoSize = true;
            this.chktotal.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chktotal.Location = new System.Drawing.Point(154, 112);
            this.chktotal.Name = "chktotal";
            this.chktotal.Size = new System.Drawing.Size(57, 22);
            this.chktotal.TabIndex = 20;
            this.chktotal.Text = "Total";
            this.chktotal.UseVisualStyleBackColor = true;
            // 
            // chkAmount
            // 
            this.chkAmount.AutoSize = true;
            this.chkAmount.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chkAmount.Location = new System.Drawing.Point(39, 112);
            this.chkAmount.Name = "chkAmount";
            this.chkAmount.Size = new System.Drawing.Size(77, 22);
            this.chkAmount.TabIndex = 19;
            this.chkAmount.Text = "Amount";
            this.chkAmount.UseVisualStyleBackColor = true;
            // 
            // cmbmonth
            // 
            this.cmbmonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbmonth.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmbmonth.FormattingEnabled = true;
            this.cmbmonth.Items.AddRange(new object[] {
            "JAN",
            "FEB",
            "MAR",
            "APR",
            "MAY ",
            "JUN",
            "JUL",
            "AUG",
            "SEP",
            "OCT",
            "NOV ",
            "DEC"});
            this.cmbmonth.Location = new System.Drawing.Point(124, 27);
            this.cmbmonth.Name = "cmbmonth";
            this.cmbmonth.Size = new System.Drawing.Size(100, 26);
            this.cmbmonth.TabIndex = 18;
            // 
            // txtyear
            // 
            this.txtyear.BackColor = System.Drawing.SystemColors.Window;
            this.txtyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtyear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtyear.Location = new System.Drawing.Point(225, 27);
            this.txtyear.MaxLength = 4;
            this.txtyear.Name = "txtyear";
            this.txtyear.Size = new System.Drawing.Size(170, 26);
            this.txtyear.TabIndex = 17;
            this.txtyear.Tag = "S Year";
            // 
            // lblMonYear
            // 
            this.lblMonYear.AutoSize = true;
            this.lblMonYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblMonYear.Location = new System.Drawing.Point(19, 30);
            this.lblMonYear.Name = "lblMonYear";
            this.lblMonYear.Size = new System.Drawing.Size(98, 18);
            this.lblMonYear.TabIndex = 16;
            this.lblMonYear.Text = "Month && Year :";
            // 
            // lbhelp
            // 
            this.lbhelp.AutoSize = true;
            this.lbhelp.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbhelp.ForeColor = System.Drawing.Color.Blue;
            this.lbhelp.Location = new System.Drawing.Point(422, 71);
            this.lbhelp.Name = "lbhelp";
            this.lbhelp.Size = new System.Drawing.Size(113, 18);
            this.lbhelp.TabIndex = 15;
            this.lbhelp.Text = "Press F1 For Help";
            this.lbhelp.Visible = false;
            // 
            // txtElementName
            // 
            this.txtElementName.BackColor = System.Drawing.SystemColors.Window;
            this.txtElementName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtElementName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtElementName.Location = new System.Drawing.Point(225, 68);
            this.txtElementName.MaxLength = 4;
            this.txtElementName.Name = "txtElementName";
            this.txtElementName.Size = new System.Drawing.Size(170, 26);
            this.txtElementName.TabIndex = 1;
            this.txtElementName.Tag = "S Element Name";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(330, 407);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 3;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(715, 415);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(126, 18);
            this.label1.TabIndex = 8;
            this.label1.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(430, 407);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 4;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrdEmpPayEleMap
            // 
            this.GrdEmpPayEleMap.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEmpPayEleMap.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdEmpPayEleMap.ColumnHeadersHeight = 55;
            this.GrdEmpPayEleMap.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdEmpPayEleMap.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn1,
            this.dataGridViewTextBoxColumn2,
            this.LeaveDate,
            this.DayName,
            this.Column4,
            this.Column5,
            this.Column6,
            this.Column1,
            this.Column2});
            this.GrdEmpPayEleMap.GridColor = System.Drawing.Color.Black;
            this.GrdEmpPayEleMap.Location = new System.Drawing.Point(8, 186);
            this.GrdEmpPayEleMap.Name = "GrdEmpPayEleMap";
            this.GrdEmpPayEleMap.RowHeadersWidth = 40;
            this.GrdEmpPayEleMap.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdEmpPayEleMap.Size = new System.Drawing.Size(863, 207);
            this.GrdEmpPayEleMap.TabIndex = 2;
            this.GrdEmpPayEleMap.Tag = "SSSSSSSOO";
            this.GrdEmpPayEleMap.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdEmpPayEleMap_CellContentClick);
            this.GrdEmpPayEleMap.CellValidated += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdEmpPayEleMap_CellValidated);
            this.GrdEmpPayEleMap.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdEmpPayEleMap_RowsAdded);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Employee Code";
            this.dataGridViewTextBoxColumn1.MaxInputLength = 200;
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Visible = false;
            this.dataGridViewTextBoxColumn1.Width = 90;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Employee Name";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 165;
            // 
            // LeaveDate
            // 
            this.LeaveDate.HeaderText = "Percentage / Amount";
            this.LeaveDate.Items.AddRange(new object[] {
            "Percentage",
            "Amount"});
            this.LeaveDate.Name = "LeaveDate";
            this.LeaveDate.Resizable = System.Windows.Forms.DataGridViewTriState.False;
            this.LeaveDate.ToolTipText = " ";
            // 
            // DayName
            // 
            this.DayName.DecimalLength = 2;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F2";
            this.DayName.DefaultCellStyle = dataGridViewCellStyle2;
            this.DayName.HeaderText = "Value";
            this.DayName.Name = "DayName";
            this.DayName.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.DayName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DayName.Width = 90;
            // 
            // Column4
            // 
            this.Column4.HeaderText = "Monthly / Daily";
            this.Column4.Items.AddRange(new object[] {
            "M",
            "D"});
            this.Column4.Name = "Column4";
            this.Column4.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // Column5
            // 
            this.Column5.HeaderText = "Total / Worked Days";
            this.Column5.Items.AddRange(new object[] {
            "Total days",
            "Worked days",
            "Persoal days"});
            this.Column5.Name = "Column5";
            this.Column5.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column5.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // Column6
            // 
            this.Column6.HeaderText = "Applicable";
            this.Column6.Items.AddRange(new object[] {
            "Yes",
            "No"});
            this.Column6.Name = "Column6";
            // 
            // Column1
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle3.Format = "F2";
            dataGridViewCellStyle3.NullValue = false;
            this.Column1.DefaultCellStyle = dataGridViewCellStyle3;
            this.Column1.HeaderText = "Revised";
            this.Column1.Name = "Column1";
            this.Column1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column1.Width = 65;
            // 
            // Column2
            // 
            this.Column2.DecimalLength = 2;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle4.Format = "F2";
            this.Column2.DefaultCellStyle = dataGridViewCellStyle4;
            this.Column2.HeaderText = "Pre Amount";
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            this.Column2.Resizable = System.Windows.Forms.DataGridViewTriState.False;
            this.Column2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column2.Width = 105;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Edit.Controls.Add(this.CmbSMonth);
            this.Edit.Controls.Add(this.txtSYear);
            this.Edit.Controls.Add(this.label2);
            this.Edit.Controls.Add(this.LblEleHlp);
            this.Edit.Controls.Add(this.TxtSElementName);
            this.Edit.Controls.Add(this.GrdSElementCode);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.LblSElementCode);
            this.Edit.Controls.Add(this.TxtSElementCode);
            this.Edit.Location = new System.Drawing.Point(4, 27);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(877, 464);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // CmbSMonth
            // 
            this.CmbSMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbSMonth.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbSMonth.FormattingEnabled = true;
            this.CmbSMonth.Items.AddRange(new object[] {
            "JAN",
            "FEB",
            "MAR",
            "APR",
            "MAY ",
            "JUN",
            "JUL",
            "AUG",
            "SEP",
            "OCT",
            "NOV ",
            "DEC"});
            this.CmbSMonth.Location = new System.Drawing.Point(114, 76);
            this.CmbSMonth.Name = "CmbSMonth";
            this.CmbSMonth.Size = new System.Drawing.Size(100, 26);
            this.CmbSMonth.TabIndex = 21;
            this.CmbSMonth.SelectedIndexChanged += new System.EventHandler(this.CmbSMonth_SelectedIndexChanged);
            // 
            // txtSYear
            // 
            this.txtSYear.BackColor = System.Drawing.SystemColors.Window;
            this.txtSYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSYear.Location = new System.Drawing.Point(215, 76);
            this.txtSYear.MaxLength = 4;
            this.txtSYear.Name = "txtSYear";
            this.txtSYear.Size = new System.Drawing.Size(170, 26);
            this.txtSYear.TabIndex = 20;
            this.txtSYear.Tag = "";
            this.txtSYear.Leave += new System.EventHandler(this.txtSYear_Leave);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(9, 80);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(98, 18);
            this.label2.TabIndex = 19;
            this.label2.Text = "Month && Year :";
            // 
            // LblEleHlp
            // 
            this.LblEleHlp.AutoSize = true;
            this.LblEleHlp.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEleHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblEleHlp.Location = new System.Drawing.Point(344, 30);
            this.LblEleHlp.Name = "LblEleHlp";
            this.LblEleHlp.Size = new System.Drawing.Size(113, 18);
            this.LblEleHlp.TabIndex = 7;
            this.LblEleHlp.Text = "Press F1 For Help";
            this.LblEleHlp.Visible = false;
            // 
            // TxtSElementName
            // 
            this.TxtSElementName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSElementName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSElementName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSElementName.Location = new System.Drawing.Point(192, 27);
            this.TxtSElementName.MaxLength = 50;
            this.TxtSElementName.Name = "TxtSElementName";
            this.TxtSElementName.Size = new System.Drawing.Size(145, 26);
            this.TxtSElementName.TabIndex = 5;
            this.TxtSElementName.Tag = "";
            // 
            // GrdSElementCode
            // 
            this.GrdSElementCode.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSElementCode.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdSElementCode.ColumnHeadersHeight = 40;
            this.GrdSElementCode.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSElementCode.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn3,
            this.dataGridViewTextBoxColumn4,
            this.dataGridViewTextBoxColumn5,
            this.dataGridViewTextBoxColumn6,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSElementCode.GridColor = System.Drawing.Color.Black;
            this.GrdSElementCode.Location = new System.Drawing.Point(16, 140);
            this.GrdSElementCode.Name = "GrdSElementCode";
            this.GrdSElementCode.RowHeadersWidth = 70;
            this.GrdSElementCode.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSElementCode.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSElementCode.Size = new System.Drawing.Size(826, 267);
            this.GrdSElementCode.TabIndex = 1;
            this.GrdSElementCode.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSElementCode_CellContentClick);
            this.GrdSElementCode.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSLeaveCalender_RowsAdded);
            this.GrdSElementCode.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSLeaveCalender_RowsRemoved);
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "Element Code";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            this.dataGridViewTextBoxColumn3.Width = 150;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Element Name";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            this.dataGridViewTextBoxColumn4.Width = 250;
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.HeaderText = "Month";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            // 
            // dataGridViewTextBoxColumn6
            // 
            this.dataGridViewTextBoxColumn6.HeaderText = "Year";
            this.dataGridViewTextBoxColumn6.Name = "dataGridViewTextBoxColumn6";
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEdit.ToolTipText = "Edit";
            this.GrdEdit.Width = 75;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDelete.ToolTipText = "Delete";
            this.GrdDelete.Width = 75;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(433, 68);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSElementCode
            // 
            this.LblSElementCode.AutoSize = true;
            this.LblSElementCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSElementCode.Location = new System.Drawing.Point(13, 30);
            this.LblSElementCode.Name = "LblSElementCode";
            this.LblSElementCode.Size = new System.Drawing.Size(99, 18);
            this.LblSElementCode.TabIndex = 3;
            this.LblSElementCode.Text = "ElementCode :";
            // 
            // TxtSElementCode
            // 
            this.TxtSElementCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSElementCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSElementCode.Location = new System.Drawing.Point(114, 27);
            this.TxtSElementCode.Name = "TxtSElementCode";
            this.TxtSElementCode.Size = new System.Drawing.Size(79, 26);
            this.TxtSElementCode.TabIndex = 6;
            this.TxtSElementCode.TextChanged += new System.EventHandler(this.TxtSElementCode_TextChanged);
            this.TxtSElementCode.DoubleClick += new System.EventHandler(this.TxtSElementCode_DoubleClick);
            this.TxtSElementCode.Enter += new System.EventHandler(this.TxtSElementCode_Enter);
            this.TxtSElementCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSElementCode_KeyDown);
            this.TxtSElementCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSElementCode_KeyPress);
            this.TxtSElementCode.Leave += new System.EventHandler(this.TxtSElementCode_Leave);
            // 
            // Description
            // 
            this.Description.HeaderText = "Employee Code";
            this.Description.MaxInputLength = 200;
            this.Description.Name = "Description";
            this.Description.ReadOnly = true;
            this.Description.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Description.Visible = false;
            this.Description.Width = 90;
            // 
            // LeaveType
            // 
            this.LeaveType.HeaderText = "Employee Name";
            this.LeaveType.Name = "LeaveType";
            this.LeaveType.ReadOnly = true;
            this.LeaveType.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.LeaveType.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveType.Width = 165;
            // 
            // CalenderYear
            // 
            this.CalenderYear.HeaderText = "Element Code";
            this.CalenderYear.Name = "CalenderYear";
            this.CalenderYear.ReadOnly = true;
            this.CalenderYear.Width = 150;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Element Name";
            this.Column3.Name = "Column3";
            this.Column3.ReadOnly = true;
            this.Column3.Width = 250;
            // 
            // Column7
            // 
            this.Column7.HeaderText = "Month";
            this.Column7.Name = "Column7";
            // 
            // Column8
            // 
            this.Column8.HeaderText = "Year";
            this.Column8.Name = "Column8";
            // 
            // FrmEmpPayEleMap
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(890, 512);
            this.Controls.Add(this.TbCtrlEmpPayEleMap);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmEmpPayEleMap";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Employee Pay Element Mapping ";
            this.Activated += new System.EventHandler(this.FrmEmpPayEleMap_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmEmpPayEleMap_FormClosing);
            this.Load += new System.EventHandler(this.FrmEmpPayEleMap_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmEmpPayEleMap_KeyPress);
            this.TbCtrlEmpPayEleMap.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEmpPayEleMap)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSElementCode)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblElementCode;
        private System.Windows.Forms.TextBox TxtElementCode;
        private DataGridViewEx GrdEmpPayEleMap;
        private System.Windows.Forms.Label LblInsertRow;
        private System.Windows.Forms.Label LblDeleteRow;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TabControl TbCtrlEmpPayEleMap;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TabPage Edit;
        private DataGridViewEx GrdSElementCode;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSElementCode;
        private System.Windows.Forms.TextBox TxtSElementCode;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox txtElementName;
        private System.Windows.Forms.TextBox TxtSElementName;
        private System.Windows.Forms.Label lbhelp;
        private System.Windows.Forms.Label LblEleHlp;
        private System.Windows.Forms.Label lblMonYear;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox txtvalue;
        private System.Windows.Forms.CheckBox chkdeduction;
        private System.Windows.Forms.CheckBox chkmonthly;
        private System.Windows.Forms.CheckBox chktotal;
        private System.Windows.Forms.CheckBox chkAmount;
        private System.Windows.Forms.ComboBox cmbmonth;
        private System.Windows.Forms.TextBox txtyear;
        private System.Windows.Forms.Label lblS2;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.DataGridViewTextBoxColumn CalenderYear;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column3;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column7;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column8;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.DataGridViewTextBoxColumn Description;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveType;
        private System.Windows.Forms.ComboBox CmbSMonth;
        private System.Windows.Forms.TextBox txtSYear;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewComboBoxColumn LeaveDate;
        private TNumEditDataGridViewColumn DayName;
        private System.Windows.Forms.DataGridViewComboBoxColumn Column4;
        private System.Windows.Forms.DataGridViewComboBoxColumn Column5;
        private System.Windows.Forms.DataGridViewComboBoxColumn Column6;
        private System.Windows.Forms.DataGridViewCheckBoxColumn Column1;
        private TNumEditDataGridViewColumn Column2;
    }
}

