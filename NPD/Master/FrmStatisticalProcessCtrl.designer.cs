namespace SWOT_MFG
{
    partial class FrmStatisticalProcessCtrl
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmStatisticalProcessCtrl));
            this.TPCtrl = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.TxtApprovedBy = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.GrdProcess = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.label31 = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label17 = new System.Windows.Forms.Label();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.LblInsRow = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtPreparedBy = new System.Windows.Forms.TextBox();
            this.LblModel = new System.Windows.Forms.Label();
            this.LblCusName = new System.Windows.Forms.Label();
            this.TxtCustomerName = new System.Windows.Forms.TextBox();
            this.TxtCustomerCode = new System.Windows.Forms.TextBox();
            this.LblCusCode = new System.Windows.Forms.Label();
            this.lblparthelp = new System.Windows.Forms.Label();
            this.LblEntryDate = new System.Windows.Forms.Label();
            this.label23 = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtEntryDate = new System.Windows.Forms.TextBox();
            this.LblPartName = new System.Windows.Forms.Label();
            this.TxtPartName = new System.Windows.Forms.TextBox();
            this.lblpart = new System.Windows.Forms.Label();
            this.lbls1 = new System.Windows.Forms.Label();
            this.LblPartNo = new System.Windows.Forms.Label();
            this.TxtPartNo = new System.Windows.Forms.TextBox();
            this.txtAccYear = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.LblEntryNo = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdEdit = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.lblentry = new System.Windows.Forms.Label();
            this.LblSEntryNo = new System.Windows.Forms.Label();
            this.LblSHelp = new System.Windows.Forms.Label();
            this.TxtSEntryNo = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn10 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn11 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn12 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.calendarColumn1 = new SWOT_MFG.CalendarColumn();
            this.TPCtrl.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdProcess)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEdit)).BeginInit();
            this.SuspendLayout();
            // 
            // TPCtrl
            // 
            this.TPCtrl.Controls.Add(this.Add);
            this.TPCtrl.Controls.Add(this.Edit);
            this.TPCtrl.Location = new System.Drawing.Point(-2, 0);
            this.TPCtrl.Name = "TPCtrl";
            this.TPCtrl.SelectedIndex = 0;
            this.TPCtrl.Size = new System.Drawing.Size(1105, 479);
            this.TPCtrl.TabIndex = 0;
            this.TPCtrl.SelectedIndexChanged += new System.EventHandler(this.TPCtrl_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.TxtApprovedBy);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.GrdProcess);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtLocationName);
            this.Add.Controls.Add(this.label31);
            this.Add.Controls.Add(this.TxtLocationCode);
            this.Add.Controls.Add(this.label17);
            this.Add.Controls.Add(this.LblDelRow);
            this.Add.Controls.Add(this.LblInsRow);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.TxtPreparedBy);
            this.Add.Controls.Add(this.LblModel);
            this.Add.Controls.Add(this.LblCusName);
            this.Add.Controls.Add(this.TxtCustomerName);
            this.Add.Controls.Add(this.TxtCustomerCode);
            this.Add.Controls.Add(this.LblCusCode);
            this.Add.Controls.Add(this.lblparthelp);
            this.Add.Controls.Add(this.LblEntryDate);
            this.Add.Controls.Add(this.label23);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.TxtEntryDate);
            this.Add.Controls.Add(this.LblPartName);
            this.Add.Controls.Add(this.TxtPartName);
            this.Add.Controls.Add(this.lblpart);
            this.Add.Controls.Add(this.lbls1);
            this.Add.Controls.Add(this.LblPartNo);
            this.Add.Controls.Add(this.TxtPartNo);
            this.Add.Controls.Add(this.txtAccYear);
            this.Add.Controls.Add(this.TxtEntryNo);
            this.Add.Controls.Add(this.LblEntryNo);
            this.Add.Location = new System.Drawing.Point(4, 27);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1097, 448);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // TxtApprovedBy
            // 
            this.TxtApprovedBy.BackColor = System.Drawing.Color.White;
            this.TxtApprovedBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtApprovedBy.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtApprovedBy.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtApprovedBy.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtApprovedBy.Location = new System.Drawing.Point(892, 379);
            this.TxtApprovedBy.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtApprovedBy.MaxLength = 20;
            this.TxtApprovedBy.Name = "TxtApprovedBy";
            this.TxtApprovedBy.ReadOnly = true;
            this.TxtApprovedBy.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtApprovedBy.Size = new System.Drawing.Size(131, 23);
            this.TxtApprovedBy.TabIndex = 6794;
            this.TxtApprovedBy.Tag = "";
            this.TxtApprovedBy.DoubleClick += new System.EventHandler(this.TxtApprovedBy_DoubleClick);
            this.TxtApprovedBy.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtApprovedBy_KeyDown);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(803, 381);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(81, 15);
            this.label2.TabIndex = 6793;
            this.label2.Text = "Approved By :";
            // 
            // GrdProcess
            // 
            this.GrdProcess.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdProcess.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdProcess.ColumnInfo = resources.GetString("GrdProcess.ColumnInfo");
            this.GrdProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold);
            this.GrdProcess.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdProcess.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdProcess.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdProcess.Location = new System.Drawing.Point(10, 135);
            this.GrdProcess.Name = "GrdProcess";
            this.GrdProcess.Rows.Count = 2;
            this.GrdProcess.Rows.DefaultSize = 21;
            this.GrdProcess.Size = new System.Drawing.Size(1078, 238);
            this.GrdProcess.StyleInfo = resources.GetString("GrdProcess.StyleInfo");
            this.GrdProcess.TabIndex = 11;
            this.GrdProcess.Tag = "SSOOOOOOOO";
            this.GrdProcess.DoubleClick += new System.EventHandler(this.GrdProcess_DoubleClick);
            this.GrdProcess.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdProcess_KeyDown);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(1034, 381);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(56, 15);
            this.label1.TabIndex = 6792;
            this.label1.Text = "Press F1 ";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(189, 18);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(174, 21);
            this.TxtLocationName.TabIndex = 2;
            this.TxtLocationName.TabStop = false;
            // 
            // label31
            // 
            this.label31.AutoSize = true;
            this.label31.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label31.Location = new System.Drawing.Point(41, 21);
            this.label31.Name = "label31";
            this.label31.Size = new System.Drawing.Size(60, 15);
            this.label31.TabIndex = 6789;
            this.label31.Text = "Location :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(107, 18);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(93, 21);
            this.TxtLocationCode.TabIndex = 1;
            this.TxtLocationCode.Tag = "S Location";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // label17
            // 
            this.label17.AutoSize = true;
            this.label17.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label17.ForeColor = System.Drawing.Color.Blue;
            this.label17.Location = new System.Drawing.Point(384, 22);
            this.label17.Name = "label17";
            this.label17.Size = new System.Drawing.Size(105, 15);
            this.label17.TabIndex = 6788;
            this.label17.Text = "Press F1 For Help";
            this.label17.Visible = false;
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblDelRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(934, 119);
            this.LblDelRow.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(131, 15);
            this.LblDelRow.TabIndex = 184;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            this.LblDelRow.Visible = false;
            // 
            // LblInsRow
            // 
            this.LblInsRow.AutoSize = true;
            this.LblInsRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblInsRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsRow.Location = new System.Drawing.Point(22, 119);
            this.LblInsRow.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblInsRow.Name = "LblInsRow";
            this.LblInsRow.Size = new System.Drawing.Size(129, 15);
            this.LblInsRow.TabIndex = 183;
            this.LblInsRow.Text = "Press F3 To Insert Row";
            this.LblInsRow.Visible = false;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(574, 406);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(90, 32);
            this.BtnCancel.TabIndex = 11;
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
            this.BtnSubmit.Location = new System.Drawing.Point(474, 406);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(90, 32);
            this.BtnSubmit.TabIndex = 10;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtPreparedBy
            // 
            this.TxtPreparedBy.BackColor = System.Drawing.Color.White;
            this.TxtPreparedBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPreparedBy.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPreparedBy.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPreparedBy.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPreparedBy.Location = new System.Drawing.Point(107, 379);
            this.TxtPreparedBy.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtPreparedBy.MaxLength = 25;
            this.TxtPreparedBy.Name = "TxtPreparedBy";
            this.TxtPreparedBy.ReadOnly = true;
            this.TxtPreparedBy.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPreparedBy.Size = new System.Drawing.Size(110, 23);
            this.TxtPreparedBy.TabIndex = 10;
            this.TxtPreparedBy.Tag = "";
            // 
            // LblModel
            // 
            this.LblModel.AutoSize = true;
            this.LblModel.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblModel.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblModel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblModel.ForeColor = System.Drawing.Color.Black;
            this.LblModel.Location = new System.Drawing.Point(22, 381);
            this.LblModel.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblModel.Name = "LblModel";
            this.LblModel.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblModel.Size = new System.Drawing.Size(79, 15);
            this.LblModel.TabIndex = 166;
            this.LblModel.Text = "Prepared By :";
            // 
            // LblCusName
            // 
            this.LblCusName.AutoSize = true;
            this.LblCusName.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblCusName.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCusName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCusName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCusName.Location = new System.Drawing.Point(786, 95);
            this.LblCusName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblCusName.Name = "LblCusName";
            this.LblCusName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCusName.Size = new System.Drawing.Size(99, 15);
            this.LblCusName.TabIndex = 164;
            this.LblCusName.Text = "Customer Name :";
            this.LblCusName.Click += new System.EventHandler(this.LblCusName_Click);
            // 
            // TxtCustomerName
            // 
            this.TxtCustomerName.BackColor = System.Drawing.Color.White;
            this.TxtCustomerName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomerName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCustomerName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustomerName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustomerName.Location = new System.Drawing.Point(892, 95);
            this.TxtCustomerName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtCustomerName.MaxLength = 150;
            this.TxtCustomerName.Name = "TxtCustomerName";
            this.TxtCustomerName.ReadOnly = true;
            this.TxtCustomerName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustomerName.Size = new System.Drawing.Size(181, 23);
            this.TxtCustomerName.TabIndex = 9;
            this.TxtCustomerName.Tag = "";
            // 
            // TxtCustomerCode
            // 
            this.TxtCustomerCode.BackColor = System.Drawing.Color.White;
            this.TxtCustomerCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomerCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCustomerCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustomerCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustomerCode.Location = new System.Drawing.Point(107, 91);
            this.TxtCustomerCode.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtCustomerCode.MaxLength = 20;
            this.TxtCustomerCode.Name = "TxtCustomerCode";
            this.TxtCustomerCode.ReadOnly = true;
            this.TxtCustomerCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustomerCode.Size = new System.Drawing.Size(131, 23);
            this.TxtCustomerCode.TabIndex = 8;
            this.TxtCustomerCode.Tag = "";
            this.TxtCustomerCode.DoubleClick += new System.EventHandler(this.TxtCustomerCode_DoubleClick);
            this.TxtCustomerCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustomerCode_KeyDown);
            this.TxtCustomerCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustomerCode_KeyPress);
            // 
            // LblCusCode
            // 
            this.LblCusCode.AutoSize = true;
            this.LblCusCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblCusCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCusCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCusCode.ForeColor = System.Drawing.Color.Black;
            this.LblCusCode.Location = new System.Drawing.Point(6, 95);
            this.LblCusCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblCusCode.Name = "LblCusCode";
            this.LblCusCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCusCode.Size = new System.Drawing.Size(95, 15);
            this.LblCusCode.TabIndex = 159;
            this.LblCusCode.Text = "Customer Code :";
            // 
            // lblparthelp
            // 
            this.lblparthelp.AutoSize = true;
            this.lblparthelp.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lblparthelp.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblparthelp.ForeColor = System.Drawing.Color.Blue;
            this.lblparthelp.Location = new System.Drawing.Point(261, 68);
            this.lblparthelp.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblparthelp.Name = "lblparthelp";
            this.lblparthelp.Size = new System.Drawing.Size(102, 15);
            this.lblparthelp.TabIndex = 158;
            this.lblparthelp.Text = "Press F1 For Help";
            this.lblparthelp.Visible = false;
            // 
            // LblEntryDate
            // 
            this.LblEntryDate.AutoSize = true;
            this.LblEntryDate.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblEntryDate.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblEntryDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblEntryDate.Location = new System.Drawing.Point(815, 39);
            this.LblEntryDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryDate.Name = "LblEntryDate";
            this.LblEntryDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblEntryDate.Size = new System.Drawing.Size(69, 15);
            this.LblEntryDate.TabIndex = 156;
            this.LblEntryDate.Text = "Entry Date :";
            this.LblEntryDate.TextAlign = System.Drawing.ContentAlignment.TopRight;
            // 
            // label23
            // 
            this.label23.AutoSize = true;
            this.label23.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label23.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label23.ForeColor = System.Drawing.Color.Blue;
            this.label23.Location = new System.Drawing.Point(989, 37);
            this.label23.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label23.Name = "label23";
            this.label23.Size = new System.Drawing.Size(13, 15);
            this.label23.TabIndex = 155;
            this.label23.Text = "*";
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(963, 38);
            this.DTP1.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 23);
            this.DTP1.TabIndex = 4;
            this.DTP1.Visible = false;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // TxtEntryDate
            // 
            this.TxtEntryDate.BackColor = System.Drawing.Color.White;
            this.TxtEntryDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtEntryDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtEntryDate.Location = new System.Drawing.Point(892, 37);
            this.TxtEntryDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtEntryDate.MaxLength = 30;
            this.TxtEntryDate.Name = "TxtEntryDate";
            this.TxtEntryDate.ReadOnly = true;
            this.TxtEntryDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtEntryDate.Size = new System.Drawing.Size(89, 23);
            this.TxtEntryDate.TabIndex = 5;
            this.TxtEntryDate.Tag = "S Entry Date";
            // 
            // LblPartName
            // 
            this.LblPartName.AutoSize = true;
            this.LblPartName.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblPartName.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblPartName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPartName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblPartName.Location = new System.Drawing.Point(815, 68);
            this.LblPartName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblPartName.Name = "LblPartName";
            this.LblPartName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblPartName.Size = new System.Drawing.Size(70, 15);
            this.LblPartName.TabIndex = 151;
            this.LblPartName.Text = "Part Name :";
            // 
            // TxtPartName
            // 
            this.TxtPartName.BackColor = System.Drawing.Color.White;
            this.TxtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPartName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPartName.Location = new System.Drawing.Point(892, 66);
            this.TxtPartName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtPartName.MaxLength = 150;
            this.TxtPartName.Name = "TxtPartName";
            this.TxtPartName.ReadOnly = true;
            this.TxtPartName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPartName.Size = new System.Drawing.Size(181, 23);
            this.TxtPartName.TabIndex = 7;
            this.TxtPartName.Tag = "";
            // 
            // lblpart
            // 
            this.lblpart.AutoSize = true;
            this.lblpart.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lblpart.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblpart.ForeColor = System.Drawing.Color.Blue;
            this.lblpart.Location = new System.Drawing.Point(246, 71);
            this.lblpart.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblpart.Name = "lblpart";
            this.lblpart.Size = new System.Drawing.Size(13, 15);
            this.lblpart.TabIndex = 146;
            this.lblpart.Text = "*";
            // 
            // lbls1
            // 
            this.lbls1.AutoSize = true;
            this.lbls1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lbls1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls1.ForeColor = System.Drawing.Color.Blue;
            this.lbls1.Location = new System.Drawing.Point(367, 22);
            this.lbls1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lbls1.Name = "lbls1";
            this.lbls1.Size = new System.Drawing.Size(13, 15);
            this.lbls1.TabIndex = 143;
            this.lbls1.Text = "*";
            // 
            // LblPartNo
            // 
            this.LblPartNo.AutoSize = true;
            this.LblPartNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblPartNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblPartNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPartNo.ForeColor = System.Drawing.Color.Black;
            this.LblPartNo.Location = new System.Drawing.Point(47, 68);
            this.LblPartNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblPartNo.Name = "LblPartNo";
            this.LblPartNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblPartNo.Size = new System.Drawing.Size(54, 15);
            this.LblPartNo.TabIndex = 142;
            this.LblPartNo.Text = "Part No :";
            // 
            // TxtPartNo
            // 
            this.TxtPartNo.BackColor = System.Drawing.Color.White;
            this.TxtPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPartNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPartNo.Location = new System.Drawing.Point(107, 66);
            this.TxtPartNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtPartNo.MaxLength = 20;
            this.TxtPartNo.Name = "TxtPartNo";
            this.TxtPartNo.ReadOnly = true;
            this.TxtPartNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPartNo.Size = new System.Drawing.Size(131, 23);
            this.TxtPartNo.TabIndex = 6;
            this.TxtPartNo.Tag = "S Part No";
            this.TxtPartNo.DoubleClick += new System.EventHandler(this.TxtPartNo_DoubleClick);
            this.TxtPartNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartNo_KeyDown);
            this.TxtPartNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartNo_KeyPress);
            // 
            // txtAccYear
            // 
            this.txtAccYear.BackColor = System.Drawing.Color.White;
            this.txtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtAccYear.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtAccYear.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtAccYear.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtAccYear.Location = new System.Drawing.Point(167, 41);
            this.txtAccYear.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtAccYear.MaxLength = 25;
            this.txtAccYear.Name = "txtAccYear";
            this.txtAccYear.ReadOnly = true;
            this.txtAccYear.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtAccYear.Size = new System.Drawing.Size(71, 23);
            this.txtAccYear.TabIndex = 4;
            this.txtAccYear.Tag = "0";
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BackColor = System.Drawing.Color.White;
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtEntryNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtEntryNo.Location = new System.Drawing.Point(107, 41);
            this.TxtEntryNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtEntryNo.MaxLength = 25;
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtEntryNo.Size = new System.Drawing.Size(60, 23);
            this.TxtEntryNo.TabIndex = 3;
            this.TxtEntryNo.Tag = "S Entry No";
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblEntryNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblEntryNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.ForeColor = System.Drawing.Color.Black;
            this.LblEntryNo.Location = new System.Drawing.Point(42, 44);
            this.LblEntryNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblEntryNo.Size = new System.Drawing.Size(59, 15);
            this.LblEntryNo.TabIndex = 136;
            this.LblEntryNo.Text = "Entry No :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.GrdEdit);
            this.Edit.Controls.Add(this.lblentry);
            this.Edit.Controls.Add(this.LblSEntryNo);
            this.Edit.Controls.Add(this.LblSHelp);
            this.Edit.Controls.Add(this.TxtSEntryNo);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1097, 453);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // GrdEdit
            // 
            this.GrdEdit.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdEdit.ColumnInfo = resources.GetString("GrdEdit.ColumnInfo");
            this.GrdEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdEdit.Location = new System.Drawing.Point(7, 60);
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Rows.Count = 2;
            this.GrdEdit.Rows.DefaultSize = 20;
            this.GrdEdit.Size = new System.Drawing.Size(1081, 362);
            this.GrdEdit.StyleInfo = resources.GetString("GrdEdit.StyleInfo");
            this.GrdEdit.TabIndex = 439;
            this.GrdEdit.TabStop = false;
            this.GrdEdit.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdEdit_MouseClick);
            // 
            // lblentry
            // 
            this.lblentry.AutoSize = true;
            this.lblentry.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.lblentry.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblentry.ForeColor = System.Drawing.Color.Blue;
            this.lblentry.Location = new System.Drawing.Point(439, 16);
            this.lblentry.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblentry.Name = "lblentry";
            this.lblentry.Size = new System.Drawing.Size(13, 15);
            this.lblentry.TabIndex = 87;
            this.lblentry.Text = "*";
            // 
            // LblSEntryNo
            // 
            this.LblSEntryNo.AutoSize = true;
            this.LblSEntryNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSEntryNo.Location = new System.Drawing.Point(217, 16);
            this.LblSEntryNo.Name = "LblSEntryNo";
            this.LblSEntryNo.Size = new System.Drawing.Size(59, 15);
            this.LblSEntryNo.TabIndex = 84;
            this.LblSEntryNo.Tag = "";
            this.LblSEntryNo.Text = "Entry No :";
            // 
            // LblSHelp
            // 
            this.LblSHelp.AutoSize = true;
            this.LblSHelp.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(239)))), ((int)(((byte)(238)))));
            this.LblSHelp.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblSHelp.Location = new System.Drawing.Point(450, 16);
            this.LblSHelp.Name = "LblSHelp";
            this.LblSHelp.Size = new System.Drawing.Size(102, 15);
            this.LblSHelp.TabIndex = 85;
            this.LblSHelp.Text = "Press F1 For Help";
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Location = new System.Drawing.Point(282, 11);
            this.TxtSEntryNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSEntryNo.MaxLength = 15;
            this.TxtSEntryNo.Name = "TxtSEntryNo";
            this.TxtSEntryNo.ReadOnly = true;
            this.TxtSEntryNo.Size = new System.Drawing.Size(150, 26);
            this.TxtSEntryNo.TabIndex = 83;
            this.TxtSEntryNo.Tag = "";
            this.TxtSEntryNo.TextChanged += new System.EventHandler(this.TxtSEntryNo_TextChanged);
            this.TxtSEntryNo.DoubleClick += new System.EventHandler(this.TxtSEntryNo_DoubleClick);
            this.TxtSEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEntryNo_KeyPress);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(997, 23);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(90, 32);
            this.BtnShowAll.TabIndex = 86;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Description & Reason";
            this.dataGridViewTextBoxColumn1.MaxInputLength = 100;
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 200;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Approved By";
            this.dataGridViewTextBoxColumn2.MaxInputLength = 50;
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 150;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "Date";
            this.dataGridViewTextBoxColumn3.MaxInputLength = 15;
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn3.Width = 130;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Code No";
            this.dataGridViewTextBoxColumn4.MaxInputLength = 150;
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn4.Width = 150;
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.HeaderText = "Suppliercode";
            this.dataGridViewTextBoxColumn5.MaxInputLength = 150;
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.ReadOnly = true;
            this.dataGridViewTextBoxColumn5.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn5.Width = 130;
            // 
            // dataGridViewTextBoxColumn6
            // 
            this.dataGridViewTextBoxColumn6.HeaderText = "Supplier Name";
            this.dataGridViewTextBoxColumn6.MaxInputLength = 20;
            this.dataGridViewTextBoxColumn6.Name = "dataGridViewTextBoxColumn6";
            this.dataGridViewTextBoxColumn6.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn6.Width = 150;
            // 
            // dataGridViewTextBoxColumn7
            // 
            this.dataGridViewTextBoxColumn7.HeaderText = "Part No";
            this.dataGridViewTextBoxColumn7.Name = "dataGridViewTextBoxColumn7";
            this.dataGridViewTextBoxColumn7.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // dataGridViewTextBoxColumn8
            // 
            this.dataGridViewTextBoxColumn8.HeaderText = "Actual Date Of Completion";
            this.dataGridViewTextBoxColumn8.Name = "dataGridViewTextBoxColumn8";
            // 
            // dataGridViewTextBoxColumn10
            // 
            this.dataGridViewTextBoxColumn10.HeaderText = "Entry No";
            this.dataGridViewTextBoxColumn10.MaxInputLength = 15;
            this.dataGridViewTextBoxColumn10.Name = "dataGridViewTextBoxColumn10";
            this.dataGridViewTextBoxColumn10.ReadOnly = true;
            this.dataGridViewTextBoxColumn10.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn10.Width = 170;
            // 
            // dataGridViewTextBoxColumn11
            // 
            this.dataGridViewTextBoxColumn11.HeaderText = "Part No";
            this.dataGridViewTextBoxColumn11.MaxInputLength = 20;
            this.dataGridViewTextBoxColumn11.Name = "dataGridViewTextBoxColumn11";
            this.dataGridViewTextBoxColumn11.ReadOnly = true;
            this.dataGridViewTextBoxColumn11.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn11.Width = 170;
            // 
            // dataGridViewTextBoxColumn12
            // 
            this.dataGridViewTextBoxColumn12.HeaderText = "PartName";
            this.dataGridViewTextBoxColumn12.Name = "dataGridViewTextBoxColumn12";
            this.dataGridViewTextBoxColumn12.ReadOnly = true;
            this.dataGridViewTextBoxColumn12.Width = 200;
            // 
            // calendarColumn1
            // 
            this.calendarColumn1.HeaderText = "Date";
            this.calendarColumn1.Name = "calendarColumn1";
            this.calendarColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.calendarColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // FrmStatisticalProcessCtrl
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1102, 477);
            this.Controls.Add(this.TPCtrl);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmStatisticalProcessCtrl";
            this.Text = "Statistical Process Control Plan";
            this.Activated += new System.EventHandler(this.FrmStatisticalProcessCtrl_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmStatisticalProcessCtrl_FormClosing);
            this.Load += new System.EventHandler(this.FrmStatisticalProcessCtrl_Load);
            this.TPCtrl.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdProcess)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEdit)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TPCtrl;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label lblentry;
        private System.Windows.Forms.Label LblSEntryNo;
        private System.Windows.Forms.Label LblSHelp;
        private System.Windows.Forms.TextBox TxtSEntryNo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn7;
        private CalendarColumn calendarColumn1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label label31;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label17;
        private System.Windows.Forms.Label LblDelRow;
        private System.Windows.Forms.Label LblInsRow;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        public System.Windows.Forms.TextBox TxtPreparedBy;
        public System.Windows.Forms.Label LblModel;
        public System.Windows.Forms.Label LblCusName;
        public System.Windows.Forms.TextBox TxtCustomerName;
        public System.Windows.Forms.TextBox TxtCustomerCode;
        public System.Windows.Forms.Label LblCusCode;
        private System.Windows.Forms.Label lblparthelp;
        public System.Windows.Forms.Label LblEntryDate;
        private System.Windows.Forms.Label label23;
        private System.Windows.Forms.DateTimePicker DTP1;
        public System.Windows.Forms.TextBox TxtEntryDate;
        public System.Windows.Forms.Label LblPartName;
        public System.Windows.Forms.TextBox TxtPartName;
        private System.Windows.Forms.Label lblpart;
        private System.Windows.Forms.Label lbls1;
        public System.Windows.Forms.Label LblPartNo;
        public System.Windows.Forms.TextBox TxtPartNo;
        public System.Windows.Forms.TextBox txtAccYear;
        public System.Windows.Forms.TextBox TxtEntryNo;
        public System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn8;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn10;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn11;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn12;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdProcess;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdEdit;
        public System.Windows.Forms.TextBox TxtApprovedBy;
        public System.Windows.Forms.Label label2;
    }
}