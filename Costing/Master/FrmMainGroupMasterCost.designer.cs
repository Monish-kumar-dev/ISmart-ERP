namespace SWOT_MFG
{
    partial class FrmMainGroupMasterCost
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMainGroupMasterCost));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TblCtrlPrdFamilyMaster = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.lblmantory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.CmbAccount = new System.Windows.Forms.ComboBox();
            this.label9 = new System.Windows.Forms.Label();
            this.CmbFallunder = new System.Windows.Forms.ComboBox();
            this.label7 = new System.Windows.Forms.Label();
            this.label14 = new System.Windows.Forms.Label();
            this.TxtGroupName = new System.Windows.Forms.TextBox();
            this.label17 = new System.Windows.Forms.Label();
            this.TxtGroupCode = new System.Windows.Forms.TextBox();
            this.lblpartno = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrdEditGroup = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.FallsUnder = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.txtEGroup = new System.Windows.Forms.TextBox();
            this.label18 = new System.Windows.Forms.Label();
            this.Report = new System.Windows.Forms.TabPage();
            this.label4 = new System.Windows.Forms.Label();
            this.txtGrpCodeSrch = new System.Windows.Forms.TextBox();
            this.GrdRCustomer = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Help = new System.Windows.Forms.Label();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TblCtrlPrdFamilyMaster.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditGroup)).BeginInit();
            this.Report.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRCustomer)).BeginInit();
            this.SuspendLayout();
            // 
            // TblCtrlPrdFamilyMaster
            // 
            this.TblCtrlPrdFamilyMaster.Controls.Add(this.Add);
            this.TblCtrlPrdFamilyMaster.Controls.Add(this.Edit);
            this.TblCtrlPrdFamilyMaster.Controls.Add(this.Report);
            this.TblCtrlPrdFamilyMaster.Location = new System.Drawing.Point(1, 1);
            this.TblCtrlPrdFamilyMaster.Name = "TblCtrlPrdFamilyMaster";
            this.TblCtrlPrdFamilyMaster.SelectedIndex = 0;
            this.TblCtrlPrdFamilyMaster.Size = new System.Drawing.Size(821, 283);
            this.TblCtrlPrdFamilyMaster.TabIndex = 218;
            this.TblCtrlPrdFamilyMaster.SelectedIndexChanged += new System.EventHandler(this.TblCtrlPrdFamilyMaster_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(813, 257);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.LblS1);
            this.groupBox1.Controls.Add(this.lblmantory);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.CmbAccount);
            this.groupBox1.Controls.Add(this.label9);
            this.groupBox1.Controls.Add(this.CmbFallunder);
            this.groupBox1.Controls.Add(this.label7);
            this.groupBox1.Controls.Add(this.label14);
            this.groupBox1.Controls.Add(this.TxtGroupName);
            this.groupBox1.Controls.Add(this.label17);
            this.groupBox1.Controls.Add(this.TxtGroupCode);
            this.groupBox1.Controls.Add(this.lblpartno);
            this.groupBox1.Location = new System.Drawing.Point(6, 6);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(801, 248);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(404, 177);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 194;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCan_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(242, 79);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 193;
            this.label3.Text = "*";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(242, 109);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 192;
            this.label2.Text = "*";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(242, 21);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 191;
            this.label1.Text = "*";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(242, 51);
            this.LblS1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 190;
            this.LblS1.Text = "*";
            // 
            // lblmantory
            // 
            this.lblmantory.AutoSize = true;
            this.lblmantory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblmantory.ForeColor = System.Drawing.Color.Blue;
            this.lblmantory.Location = new System.Drawing.Point(623, 213);
            this.lblmantory.Name = "lblmantory";
            this.lblmantory.Size = new System.Drawing.Size(109, 15);
            this.lblmantory.TabIndex = 189;
            this.lblmantory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(296, 177);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 5;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // CmbAccount
            // 
            this.CmbAccount.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbAccount.FormattingEnabled = true;
            this.CmbAccount.ItemHeight = 13;
            this.CmbAccount.Items.AddRange(new object[] {
            "Debit",
            "Credit"});
            this.CmbAccount.Location = new System.Drawing.Point(261, 108);
            this.CmbAccount.Name = "CmbAccount";
            this.CmbAccount.Size = new System.Drawing.Size(181, 21);
            this.CmbAccount.TabIndex = 4;
            this.CmbAccount.Tag = "S Account Nature";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(1, 145);
            this.label9.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(0, 15);
            this.label9.TabIndex = 44;
            // 
            // CmbFallunder
            // 
            this.CmbFallunder.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbFallunder.DropDownWidth = 196;
            this.CmbFallunder.FormattingEnabled = true;
            this.CmbFallunder.ItemHeight = 13;
            this.CmbFallunder.Items.AddRange(new object[] {
            "Direct Expenses",
            "Indirect Expenses",
            "Direct Income",
            "Indirect Income",
            "Purchase Accounts",
            "Sales Accounts",
            "Fixed Assets",
            "Current Assets",
            "Current Liabilities",
            "Fixed Liabilities"});
            this.CmbFallunder.Location = new System.Drawing.Point(261, 79);
            this.CmbFallunder.Name = "CmbFallunder";
            this.CmbFallunder.Size = new System.Drawing.Size(181, 21);
            this.CmbFallunder.TabIndex = 3;
            this.CmbFallunder.Tag = "S Falls Under";
            this.CmbFallunder.SelectedIndexChanged += new System.EventHandler(this.CmbFallunder_SelectedIndexChanged);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(156, 109);
            this.label7.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(90, 15);
            this.label7.TabIndex = 28;
            this.label7.Text = "AccountNature:";
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.Location = new System.Drawing.Point(174, 79);
            this.label14.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(70, 15);
            this.label14.TabIndex = 24;
            this.label14.Text = "FallsUnder:";
            // 
            // TxtGroupName
            // 
            this.TxtGroupName.BackColor = System.Drawing.Color.White;
            this.TxtGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGroupName.Location = new System.Drawing.Point(262, 49);
            this.TxtGroupName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtGroupName.Name = "TxtGroupName";
            this.TxtGroupName.Size = new System.Drawing.Size(181, 21);
            this.TxtGroupName.TabIndex = 2;
            this.TxtGroupName.Tag = "S Group Name";
            this.TxtGroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGroupName_KeyPress);
            // 
            // label17
            // 
            this.label17.AutoSize = true;
            this.label17.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label17.Location = new System.Drawing.Point(168, 49);
            this.label17.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label17.Name = "label17";
            this.label17.Size = new System.Drawing.Size(78, 15);
            this.label17.TabIndex = 18;
            this.label17.Text = "GroupName:";
            // 
            // TxtGroupCode
            // 
            this.TxtGroupCode.BackColor = System.Drawing.Color.White;
            this.TxtGroupCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGroupCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGroupCode.Location = new System.Drawing.Point(262, 19);
            this.TxtGroupCode.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtGroupCode.Name = "TxtGroupCode";
            this.TxtGroupCode.ReadOnly = true;
            this.TxtGroupCode.Size = new System.Drawing.Size(180, 21);
            this.TxtGroupCode.TabIndex = 1;
            this.TxtGroupCode.Tag = "S GroupCode";
            this.TxtGroupCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGroupCode_KeyPress);
            // 
            // lblpartno
            // 
            this.lblpartno.AutoSize = true;
            this.lblpartno.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblpartno.Location = new System.Drawing.Point(167, 18);
            this.lblpartno.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblpartno.Name = "lblpartno";
            this.lblpartno.Size = new System.Drawing.Size(79, 15);
            this.lblpartno.TabIndex = 16;
            this.lblpartno.Text = " GroupCode: ";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.LblHelp);
            this.Edit.Controls.Add(this.GrdEditGroup);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.txtEGroup);
            this.Edit.Controls.Add(this.label18);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(813, 257);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(368, 22);
            this.LblHelp.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 22;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // GrdEditGroup
            // 
            this.GrdEditGroup.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEditGroup.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdEditGroup.ColumnHeadersHeight = 40;
            this.GrdEditGroup.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdEditGroup.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn1,
            this.dataGridViewTextBoxColumn2,
            this.FallsUnder,
            this.Column4,
            this.Column2,
            this.Column3});
            this.GrdEditGroup.GridColor = System.Drawing.Color.Black;
            this.GrdEditGroup.Location = new System.Drawing.Point(8, 47);
            this.GrdEditGroup.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrdEditGroup.Name = "GrdEditGroup";
            this.GrdEditGroup.ReadOnly = true;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle4.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle4.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle4.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle4.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle4.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdEditGroup.RowHeadersDefaultCellStyle = dataGridViewCellStyle4;
            this.GrdEditGroup.RowHeadersWidth = 70;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdEditGroup.RowsDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdEditGroup.Size = new System.Drawing.Size(799, 201);
            this.GrdEditGroup.TabIndex = 21;
            this.GrdEditGroup.Tag = "";
            this.GrdEditGroup.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdEditGroup_CellContentClick_1);
            // 
            // dataGridViewTextBoxColumn1
            // 
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.dataGridViewTextBoxColumn1.DefaultCellStyle = dataGridViewCellStyle2;
            this.dataGridViewTextBoxColumn1.HeaderText = "Main Group_Code";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 125;
            // 
            // dataGridViewTextBoxColumn2
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.dataGridViewTextBoxColumn2.DefaultCellStyle = dataGridViewCellStyle3;
            this.dataGridViewTextBoxColumn2.HeaderText = "Main Group_Name";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 200;
            // 
            // FallsUnder
            // 
            this.FallsUnder.HeaderText = "Fallsunder";
            this.FallsUnder.Name = "FallsUnder";
            this.FallsUnder.ReadOnly = true;
            // 
            // Column4
            // 
            this.Column4.HeaderText = "AccountNature";
            this.Column4.Name = "Column4";
            this.Column4.ReadOnly = true;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Edit";
            this.Column2.Image = ((System.Drawing.Image)(resources.GetObject("Column2.Image")));
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Delete";
            this.Column3.Image = ((System.Drawing.Image)(resources.GetObject("Column3.Image")));
            this.Column3.Name = "Column3";
            this.Column3.ReadOnly = true;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(563, 12);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 20;
            this.BtnShowAll.Text = "&ShowAll";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // txtEGroup
            // 
            this.txtEGroup.BackColor = System.Drawing.Color.White;
            this.txtEGroup.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtEGroup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtEGroup.Location = new System.Drawing.Point(182, 20);
            this.txtEGroup.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtEGroup.Name = "txtEGroup";
            this.txtEGroup.ReadOnly = true;
            this.txtEGroup.Size = new System.Drawing.Size(178, 21);
            this.txtEGroup.TabIndex = 17;
            this.txtEGroup.Tag = "";
            this.txtEGroup.TextChanged += new System.EventHandler(this.txtEGroup_TextChanged);
            this.txtEGroup.VisibleChanged += new System.EventHandler(this.txtEGroup_VisibleChanged);
            this.txtEGroup.DoubleClick += new System.EventHandler(this.txtEGroup_DoubleClick);
            this.txtEGroup.Enter += new System.EventHandler(this.txtEGroup_Enter);
            this.txtEGroup.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtEGroup_KeyDown);
            this.txtEGroup.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtEGroup_KeyPress);
            this.txtEGroup.Leave += new System.EventHandler(this.txtEGroup_Leave);
            // 
            // label18
            // 
            this.label18.AutoSize = true;
            this.label18.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label18.Location = new System.Drawing.Point(74, 22);
            this.label18.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label18.Name = "label18";
            this.label18.Size = new System.Drawing.Size(110, 15);
            this.label18.TabIndex = 18;
            this.label18.Text = "Main Group Code :";
            // 
            // Report
            // 
            this.Report.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Report.Controls.Add(this.label4);
            this.Report.Controls.Add(this.txtGrpCodeSrch);
            this.Report.Controls.Add(this.GrdRCustomer);
            this.Report.Controls.Add(this.Help);
            this.Report.Controls.Add(this.BtnExport);
            this.Report.Controls.Add(this.BtnRefresh);
            this.Report.Controls.Add(this.BtnProcess);
            this.Report.Location = new System.Drawing.Point(4, 22);
            this.Report.Name = "Report";
            this.Report.Size = new System.Drawing.Size(813, 257);
            this.Report.TabIndex = 4;
            this.Report.Text = "Report";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(19, 15);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(110, 15);
            this.label4.TabIndex = 250;
            this.label4.Text = "Main Group Code :";
            // 
            // txtGrpCodeSrch
            // 
            this.txtGrpCodeSrch.BackColor = System.Drawing.Color.White;
            this.txtGrpCodeSrch.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtGrpCodeSrch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtGrpCodeSrch.Location = new System.Drawing.Point(153, 9);
            this.txtGrpCodeSrch.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtGrpCodeSrch.Name = "txtGrpCodeSrch";
            this.txtGrpCodeSrch.ReadOnly = true;
            this.txtGrpCodeSrch.Size = new System.Drawing.Size(170, 21);
            this.txtGrpCodeSrch.TabIndex = 249;
            this.txtGrpCodeSrch.Tag = "";
            this.txtGrpCodeSrch.DoubleClick += new System.EventHandler(this.txtGrpCodeSrch_DoubleClick);
            this.txtGrpCodeSrch.Enter += new System.EventHandler(this.txtGrpCodeSrch_Enter);
            this.txtGrpCodeSrch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtGrpCodeSrch_KeyDown);
            this.txtGrpCodeSrch.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtGrpCodeSrch_KeyPress);
            this.txtGrpCodeSrch.Leave += new System.EventHandler(this.txtGrpCodeSrch_Leave);
            // 
            // GrdRCustomer
            // 
            this.GrdRCustomer.BackColor = System.Drawing.Color.White;
            this.GrdRCustomer.ColumnInfo = resources.GetString("GrdRCustomer.ColumnInfo");
            this.GrdRCustomer.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdRCustomer.ForeColor = System.Drawing.Color.Black;
            this.GrdRCustomer.Location = new System.Drawing.Point(83, 38);
            this.GrdRCustomer.Name = "GrdRCustomer";
            this.GrdRCustomer.Rows.Count = 1;
            this.GrdRCustomer.Rows.DefaultSize = 20;
            this.GrdRCustomer.Size = new System.Drawing.Size(647, 211);
            this.GrdRCustomer.StyleInfo = resources.GetString("GrdRCustomer.StyleInfo");
            this.GrdRCustomer.TabIndex = 243;
            // 
            // Help
            // 
            this.Help.AutoSize = true;
            this.Help.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Help.ForeColor = System.Drawing.Color.Blue;
            this.Help.Location = new System.Drawing.Point(332, 12);
            this.Help.Name = "Help";
            this.Help.Size = new System.Drawing.Size(55, 15);
            this.Help.TabIndex = 248;
            this.Help.Text = "Press F1";
            this.Help.Visible = false;
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.WhiteSmoke;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(484, 5);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(4);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(72, 27);
            this.BtnExport.TabIndex = 246;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.WhiteSmoke;
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(567, 5);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(4);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(72, 27);
            this.BtnRefresh.TabIndex = 245;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(392, 6);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(77, 27);
            this.BtnProcess.TabIndex = 244;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // FrmMainGroupMasterCost
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(823, 284);
            this.Controls.Add(this.TblCtrlPrdFamilyMaster);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMainGroupMasterCost";
            this.Text = "Main Group ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMainGroupMaster_FormClosing);
            this.Load += new System.EventHandler(this.FrmMainGroupMaster_Load);
            this.TblCtrlPrdFamilyMaster.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditGroup)).EndInit();
            this.Report.ResumeLayout(false);
            this.Report.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRCustomer)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TblCtrlPrdFamilyMaster;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.ComboBox CmbAccount;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.ComboBox CmbFallunder;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.TextBox TxtGroupName;
        private System.Windows.Forms.Label label17;
        private System.Windows.Forms.TextBox TxtGroupCode;
        private System.Windows.Forms.Label lblpartno;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.TextBox txtEGroup;
        private System.Windows.Forms.Label label18;
        private System.Windows.Forms.Button BtnShowAll;
        private SWOT_MFG.DataGridViewEx GrdEditGroup;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn FallsUnder;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewImageColumn Column2;
        private System.Windows.Forms.DataGridViewImageColumn Column3;
        private System.Windows.Forms.Label lblmantory;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TabPage Report;
        private System.Windows.Forms.TextBox txtGrpCodeSrch;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdRCustomer;
        private System.Windows.Forms.Label Help;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button BtnCancel;
    }
}