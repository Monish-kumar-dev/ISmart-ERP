namespace SWOT_MFG
{
    partial class FrmProductFamilyMaster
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProductFamilyMaster));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle9 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle10 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle8 = new System.Windows.Forms.DataGridViewCellStyle();
            this.Report = new System.Windows.Forms.TabPage();
            this.txtGrpCodeSrch = new System.Windows.Forms.TextBox();
            this.Help = new System.Windows.Forms.Label();
            this.GrdRCustomer = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label6 = new System.Windows.Forms.Label();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.label7 = new System.Windows.Forms.Label();
            this.BtnShow = new System.Windows.Forms.Button();
            this.txtEGroup = new System.Windows.Forms.TextBox();
            this.GrdEditGroup = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.label2 = new System.Windows.Forms.Label();
            this.Add = new System.Windows.Forms.TabPage();
            this.label3 = new System.Windows.Forms.Label();
            this.label9 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.txtGroupName = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtGroupCode = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.lblpartno = new System.Windows.Forms.Label();
            this.lblmantory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCan = new System.Windows.Forms.Button();
            this.GrdFamily = new SWOT_MFG.DataGridViewEx();
            this.OPCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.OPName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TblCtrlPrdFamilyMaster = new System.Windows.Forms.TabControl();
            this.Report.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRCustomer)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditGroup)).BeginInit();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdFamily)).BeginInit();
            this.TblCtrlPrdFamilyMaster.SuspendLayout();
            this.SuspendLayout();
            // 
            // Report
            // 
            this.Report.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Report.Controls.Add(this.txtGrpCodeSrch);
            this.Report.Controls.Add(this.Help);
            this.Report.Controls.Add(this.GrdRCustomer);
            this.Report.Controls.Add(this.label6);
            this.Report.Controls.Add(this.BtnExport);
            this.Report.Controls.Add(this.BtnRefresh);
            this.Report.Controls.Add(this.BtnProcess);
            this.Report.Location = new System.Drawing.Point(4, 22);
            this.Report.Name = "Report";
            this.Report.Size = new System.Drawing.Size(645, 344);
            this.Report.TabIndex = 5;
            this.Report.Text = "Report";
            // 
            // txtGrpCodeSrch
            // 
            this.txtGrpCodeSrch.BackColor = System.Drawing.Color.White;
            this.txtGrpCodeSrch.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtGrpCodeSrch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtGrpCodeSrch.Location = new System.Drawing.Point(97, 19);
            this.txtGrpCodeSrch.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtGrpCodeSrch.Name = "txtGrpCodeSrch";
            this.txtGrpCodeSrch.ReadOnly = true;
            this.txtGrpCodeSrch.Size = new System.Drawing.Size(178, 21);
            this.txtGrpCodeSrch.TabIndex = 242;
            this.txtGrpCodeSrch.Tag = "";
            this.txtGrpCodeSrch.Click += new System.EventHandler(this.txtGrpCodeSrch_Click);
            this.txtGrpCodeSrch.Enter += new System.EventHandler(this.txtGrpCodeSrch_Enter);
            this.txtGrpCodeSrch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtGrpCodeSrch_KeyDown);
            this.txtGrpCodeSrch.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtGrpCodeSrch_KeyPress);
            this.txtGrpCodeSrch.Leave += new System.EventHandler(this.txtGrpCodeSrch_Leave);
            // 
            // Help
            // 
            this.Help.AutoSize = true;
            this.Help.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Help.ForeColor = System.Drawing.Color.Blue;
            this.Help.Location = new System.Drawing.Point(282, 23);
            this.Help.Name = "Help";
            this.Help.Size = new System.Drawing.Size(55, 15);
            this.Help.TabIndex = 241;
            this.Help.Text = "Press F1";
            this.Help.Visible = false;
            // 
            // GrdRCustomer
            // 
            this.GrdRCustomer.BackColor = System.Drawing.Color.White;
            this.GrdRCustomer.ColumnInfo = resources.GetString("GrdRCustomer.ColumnInfo");
            this.GrdRCustomer.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdRCustomer.ForeColor = System.Drawing.Color.Black;
            this.GrdRCustomer.Location = new System.Drawing.Point(10, 53);
            this.GrdRCustomer.Name = "GrdRCustomer";
            this.GrdRCustomer.Rows.Count = 1;
            this.GrdRCustomer.Rows.DefaultSize = 20;
            this.GrdRCustomer.Size = new System.Drawing.Size(625, 284);
            this.GrdRCustomer.StyleInfo = resources.GetString("GrdRCustomer.StyleInfo");
            this.GrdRCustomer.TabIndex = 1;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(28, 23);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(64, 13);
            this.label6.TabIndex = 239;
            this.label6.Text = "Group Code";
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.WhiteSmoke;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(444, 14);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(4);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(80, 27);
            this.BtnExport.TabIndex = 238;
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
            this.BtnRefresh.Location = new System.Drawing.Point(527, 14);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(4);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(80, 27);
            this.BtnRefresh.TabIndex = 237;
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
            this.BtnProcess.Location = new System.Drawing.Point(352, 15);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(85, 27);
            this.BtnProcess.TabIndex = 236;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // Edit
            // 
            this.Edit.Controls.Add(this.label7);
            this.Edit.Controls.Add(this.BtnShow);
            this.Edit.Controls.Add(this.txtEGroup);
            this.Edit.Controls.Add(this.GrdEditGroup);
            this.Edit.Controls.Add(this.label2);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(645, 344);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            this.Edit.UseVisualStyleBackColor = true;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(322, 39);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(105, 15);
            this.label7.TabIndex = 64;
            this.label7.Text = "Press F1 For Help";
            // 
            // BtnShow
            // 
            this.BtnShow.BackColor = System.Drawing.Color.White;
            this.BtnShow.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShow.BackgroundImage")));
            this.BtnShow.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShow.ForeColor = System.Drawing.Color.White;
            this.BtnShow.Location = new System.Drawing.Point(434, 29);
            this.BtnShow.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(100, 34);
            this.BtnShow.TabIndex = 19;
            this.BtnShow.Text = "&ShowAll";
            this.BtnShow.UseVisualStyleBackColor = false;
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // txtEGroup
            // 
            this.txtEGroup.BackColor = System.Drawing.Color.White;
            this.txtEGroup.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtEGroup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtEGroup.Location = new System.Drawing.Point(137, 37);
            this.txtEGroup.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtEGroup.Name = "txtEGroup";
            this.txtEGroup.ReadOnly = true;
            this.txtEGroup.Size = new System.Drawing.Size(178, 21);
            this.txtEGroup.TabIndex = 17;
            this.txtEGroup.Tag = "";
            this.txtEGroup.TextChanged += new System.EventHandler(this.textBox2_TextChanged);
            this.txtEGroup.DoubleClick += new System.EventHandler(this.txtEGroup_DoubleClick);
            this.txtEGroup.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtEGroup_KeyDown);
            this.txtEGroup.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtEGroup_KeyPress);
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
            this.Column2,
            this.Column3});
            this.GrdEditGroup.GridColor = System.Drawing.Color.Black;
            this.GrdEditGroup.Location = new System.Drawing.Point(20, 86);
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
            this.GrdEditGroup.Size = new System.Drawing.Size(599, 244);
            this.GrdEditGroup.TabIndex = 4;
            this.GrdEditGroup.Tag = "";
            this.GrdEditGroup.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdEditGroup_CellContentClick);
            // 
            // dataGridViewTextBoxColumn1
            // 
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.dataGridViewTextBoxColumn1.DefaultCellStyle = dataGridViewCellStyle2;
            this.dataGridViewTextBoxColumn1.HeaderText = "Group Code";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 125;
            // 
            // dataGridViewTextBoxColumn2
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.dataGridViewTextBoxColumn2.DefaultCellStyle = dataGridViewCellStyle3;
            this.dataGridViewTextBoxColumn2.HeaderText = "Group Name";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 200;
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
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(61, 39);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(79, 15);
            this.label2.TabIndex = 18;
            this.label2.Text = "Group Code :";
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.label9);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.txtGroupName);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.label8);
            this.Add.Controls.Add(this.TxtGroupCode);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.lblpartno);
            this.Add.Controls.Add(this.lblmantory);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCan);
            this.Add.Controls.Add(this.GrdFamily);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(645, 344);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(395, 39);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 189;
            this.label3.Text = "*";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Blue;
            this.label9.Location = new System.Drawing.Point(373, 97);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(132, 14);
            this.label9.TabIndex = 194;
            this.label9.Text = "Press F2 To Delete Row";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(104, 35);
            this.LblS1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 188;
            this.LblS1.Text = "*";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(373, 100);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(132, 14);
            this.label5.TabIndex = 194;
            this.label5.Text = "Press F2 To Delete Row";
            // 
            // txtGroupName
            // 
            this.txtGroupName.BackColor = System.Drawing.Color.White;
            this.txtGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtGroupName.Location = new System.Drawing.Point(415, 39);
            this.txtGroupName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtGroupName.Name = "txtGroupName";
            this.txtGroupName.Size = new System.Drawing.Size(201, 21);
            this.txtGroupName.TabIndex = 17;
            this.txtGroupName.Tag = "";
            this.txtGroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtGroupName_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(310, 39);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(84, 15);
            this.label1.TabIndex = 18;
            this.label1.Text = "Group Name :";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(146, 97);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(127, 14);
            this.label8.TabIndex = 193;
            this.label8.Text = "Press F3 To Insert Row";
            // 
            // TxtGroupCode
            // 
            this.TxtGroupCode.BackColor = System.Drawing.Color.White;
            this.TxtGroupCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGroupCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGroupCode.Location = new System.Drawing.Point(124, 39);
            this.TxtGroupCode.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtGroupCode.Name = "TxtGroupCode";
            this.TxtGroupCode.Size = new System.Drawing.Size(178, 21);
            this.TxtGroupCode.TabIndex = 15;
            this.TxtGroupCode.Tag = "S GroupCode";
            this.TxtGroupCode.DoubleClick += new System.EventHandler(this.TxtGroupCode_DoubleClick);
            this.TxtGroupCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtGroupCode_KeyDown);
            this.TxtGroupCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGroupCode_KeyPress);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(146, 100);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(127, 14);
            this.label4.TabIndex = 193;
            this.label4.Text = "Press F3 To Insert Row";
            // 
            // lblpartno
            // 
            this.lblpartno.AutoSize = true;
            this.lblpartno.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblpartno.Location = new System.Drawing.Point(29, 39);
            this.lblpartno.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblpartno.Name = "lblpartno";
            this.lblpartno.Size = new System.Drawing.Size(79, 15);
            this.lblpartno.TabIndex = 16;
            this.lblpartno.Text = "Group Code :";
            // 
            // lblmantory
            // 
            this.lblmantory.AutoSize = true;
            this.lblmantory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblmantory.ForeColor = System.Drawing.Color.Blue;
            this.lblmantory.Location = new System.Drawing.Point(451, 315);
            this.lblmantory.Name = "lblmantory";
            this.lblmantory.Size = new System.Drawing.Size(109, 15);
            this.lblmantory.TabIndex = 66;
            this.lblmantory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(188, 296);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 5;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCan
            // 
            this.BtnCan.BackColor = System.Drawing.Color.White;
            this.BtnCan.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCan.BackgroundImage")));
            this.BtnCan.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCan.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCan.ForeColor = System.Drawing.Color.White;
            this.BtnCan.Location = new System.Drawing.Point(288, 296);
            this.BtnCan.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCan.Name = "BtnCan";
            this.BtnCan.Size = new System.Drawing.Size(100, 34);
            this.BtnCan.TabIndex = 6;
            this.BtnCan.Text = "&Cancel";
            this.BtnCan.UseVisualStyleBackColor = false;
            this.BtnCan.Click += new System.EventHandler(this.BtnCan_Click);
            // 
            // GrdFamily
            // 
            this.GrdFamily.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle6.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle6.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle6.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle6.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle6.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdFamily.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle6;
            this.GrdFamily.ColumnHeadersHeight = 40;
            this.GrdFamily.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdFamily.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.OPCode,
            this.OPName});
            this.GrdFamily.GridColor = System.Drawing.Color.Black;
            this.GrdFamily.Location = new System.Drawing.Point(124, 117);
            this.GrdFamily.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrdFamily.Name = "GrdFamily";
            dataGridViewCellStyle9.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle9.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle9.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle9.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle9.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle9.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdFamily.RowHeadersDefaultCellStyle = dataGridViewCellStyle9;
            this.GrdFamily.RowHeadersWidth = 70;
            dataGridViewCellStyle10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdFamily.RowsDefaultCellStyle = dataGridViewCellStyle10;
            this.GrdFamily.Size = new System.Drawing.Size(406, 153);
            this.GrdFamily.TabIndex = 3;
            this.GrdFamily.Tag = "SS";
            this.GrdFamily.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdFamily_CellContentClick);
            this.GrdFamily.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdFamily_RowsAdded);
            this.GrdFamily.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdFamily_RowsRemoved);
            this.GrdFamily.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdFamily_KeyDown);
            this.GrdFamily.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdFamily_KeyPress);
            // 
            // OPCode
            // 
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.OPCode.DefaultCellStyle = dataGridViewCellStyle7;
            this.OPCode.HeaderText = "Family Code";
            this.OPCode.Name = "OPCode";
            this.OPCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.OPCode.Width = 125;
            // 
            // OPName
            // 
            dataGridViewCellStyle8.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.OPName.DefaultCellStyle = dataGridViewCellStyle8;
            this.OPName.HeaderText = "Family Name";
            this.OPName.Name = "OPName";
            this.OPName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.OPName.Width = 200;
            // 
            // TblCtrlPrdFamilyMaster
            // 
            this.TblCtrlPrdFamilyMaster.Controls.Add(this.Add);
            this.TblCtrlPrdFamilyMaster.Controls.Add(this.Edit);
            this.TblCtrlPrdFamilyMaster.Controls.Add(this.Report);
            this.TblCtrlPrdFamilyMaster.Location = new System.Drawing.Point(5, 4);
            this.TblCtrlPrdFamilyMaster.Name = "TblCtrlPrdFamilyMaster";
            this.TblCtrlPrdFamilyMaster.SelectedIndex = 0;
            this.TblCtrlPrdFamilyMaster.Size = new System.Drawing.Size(653, 370);
            this.TblCtrlPrdFamilyMaster.TabIndex = 0;
            this.TblCtrlPrdFamilyMaster.SelectedIndexChanged += new System.EventHandler(this.TblCtrlPrdFamilyMaster_SelectedIndexChanged);
            // 
            // FrmProductFamilyMaster
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(656, 375);
            this.Controls.Add(this.TblCtrlPrdFamilyMaster);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProductFamilyMaster";
            this.Text = "Product Family ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmProductFamilyMaster_FormClosing);
            this.Load += new System.EventHandler(this.FrmProductFamilyMaster_Load);
            this.Report.ResumeLayout(false);
            this.Report.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRCustomer)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditGroup)).EndInit();
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdFamily)).EndInit();
            this.TblCtrlPrdFamilyMaster.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabPage Report;
        private System.Windows.Forms.Label Help;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdRCustomer;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnShow;
        private DataGridViewEx GrdEditGroup;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label lblmantory;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCan;
        private DataGridViewEx GrdFamily;
        private System.Windows.Forms.DataGridViewTextBoxColumn OPCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn OPName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TextBox txtGroupName;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtGroupCode;
        private System.Windows.Forms.Label lblpartno;
        private System.Windows.Forms.TabControl TblCtrlPrdFamilyMaster;
        private System.Windows.Forms.TextBox txtEGroup;
        private System.Windows.Forms.TextBox txtGrpCodeSrch;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewImageColumn Column2;
        private System.Windows.Forms.DataGridViewImageColumn Column3;

    }
}