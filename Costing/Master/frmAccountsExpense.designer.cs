namespace SWOT_MFG
{
    partial class frmAccountsExpense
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(frmAccountsExpense));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle10 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle11 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle8 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle9 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TblCtrlExpense = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.CmpMonth = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtRevDate = new System.Windows.Forms.TextBox();
            this.TxtRevno = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCan = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.TxtSearch = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.Report = new System.Windows.Forms.TabPage();
            this.txtGrpCodeSrch = new System.Windows.Forms.TextBox();
            this.GrdRCustomer = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Help = new System.Windows.Forms.Label();
            this.label29 = new System.Windows.Forms.Label();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdWork = new SWOT_MFG.DataGridViewEx();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column7 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Column8 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Column9 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Column12 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column10 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column13 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column11 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEWork = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.TblCtrlExpense.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            this.Report.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRCustomer)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdWork)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEWork)).BeginInit();
            this.SuspendLayout();
            // 
            // TblCtrlExpense
            // 
            this.TblCtrlExpense.Controls.Add(this.Add);
            this.TblCtrlExpense.Controls.Add(this.Edit);
            this.TblCtrlExpense.Controls.Add(this.Report);
            this.TblCtrlExpense.Location = new System.Drawing.Point(-2, 10);
            this.TblCtrlExpense.Name = "TblCtrlExpense";
            this.TblCtrlExpense.SelectedIndex = 0;
            this.TblCtrlExpense.Size = new System.Drawing.Size(1093, 460);
            this.TblCtrlExpense.TabIndex = 4;
            this.TblCtrlExpense.SelectedIndexChanged += new System.EventHandler(this.TblCtrlExpense_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.CmpMonth);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtYear);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.TxtRevDate);
            this.Add.Controls.Add(this.TxtRevno);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCan);
            this.Add.Controls.Add(this.GrdWork);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1085, 434);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.Click += new System.EventHandler(this.Add_Click);
            // 
            // CmpMonth
            // 
            this.CmpMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmpMonth.FormattingEnabled = true;
            this.CmpMonth.Items.AddRange(new object[] {
            "JAN",
            "FEB",
            "MAR",
            "APR",
            "MAY",
            "JUN",
            "JUL",
            "AUG",
            "SEP",
            "OCT",
            "NOV",
            "DEC"});
            this.CmpMonth.Location = new System.Drawing.Point(788, 19);
            this.CmpMonth.Name = "CmpMonth";
            this.CmpMonth.Size = new System.Drawing.Size(104, 21);
            this.CmpMonth.TabIndex = 188;
            this.CmpMonth.Tag = "S Schedule Month";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.MenuHighlight;
            this.label1.Location = new System.Drawing.Point(770, 22);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 187;
            this.label1.Text = "*";
            // 
            // TxtYear
            // 
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Location = new System.Drawing.Point(894, 20);
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(79, 20);
            this.TxtYear.TabIndex = 186;
            this.TxtYear.Tag = "S Schedule Year";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(638, 19);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(116, 13);
            this.label3.TabIndex = 185;
            this.label3.Text = "Schedule Mon && Year :";
            // 
            // TxtRevDate
            // 
            this.TxtRevDate.BackColor = System.Drawing.Color.White;
            this.TxtRevDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRevDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRevDate.Location = new System.Drawing.Point(485, 18);
            this.TxtRevDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtRevDate.Name = "TxtRevDate";
            this.TxtRevDate.ReadOnly = true;
            this.TxtRevDate.Size = new System.Drawing.Size(145, 21);
            this.TxtRevDate.TabIndex = 32;
            this.TxtRevDate.Tag = "";
            // 
            // TxtRevno
            // 
            this.TxtRevno.BackColor = System.Drawing.Color.White;
            this.TxtRevno.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRevno.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRevno.Location = new System.Drawing.Point(141, 17);
            this.TxtRevno.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtRevno.Name = "TxtRevno";
            this.TxtRevno.ReadOnly = true;
            this.TxtRevno.Size = new System.Drawing.Size(145, 21);
            this.TxtRevno.TabIndex = 31;
            this.TxtRevno.Tag = "";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(367, 19);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(89, 15);
            this.label5.TabIndex = 30;
            this.label5.Text = "Revision Date :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(43, 20);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(79, 15);
            this.label4.TabIndex = 29;
            this.label4.Text = "Revision No :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(452, 394);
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
            this.BtnCan.Location = new System.Drawing.Point(552, 394);
            this.BtnCan.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCan.Name = "BtnCan";
            this.BtnCan.Size = new System.Drawing.Size(100, 34);
            this.BtnCan.TabIndex = 6;
            this.BtnCan.Text = "&Cancel";
            this.BtnCan.UseVisualStyleBackColor = false;
            this.BtnCan.Click += new System.EventHandler(this.BtnCan_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.GrdEWork);
            this.Edit.Controls.Add(this.TxtSearch);
            this.Edit.Controls.Add(this.label2);
            this.Edit.Controls.Add(this.button1);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1085, 434);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // TxtSearch
            // 
            this.TxtSearch.BackColor = System.Drawing.Color.White;
            this.TxtSearch.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSearch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSearch.Location = new System.Drawing.Point(380, 25);
            this.TxtSearch.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtSearch.Name = "TxtSearch";
            this.TxtSearch.ReadOnly = true;
            this.TxtSearch.Size = new System.Drawing.Size(178, 21);
            this.TxtSearch.TabIndex = 17;
            this.TxtSearch.Tag = "";
            this.TxtSearch.TextChanged += new System.EventHandler(this.TxtSearch_TextChanged);
            this.TxtSearch.DoubleClick += new System.EventHandler(this.TxtSearch_DoubleClick);
            this.TxtSearch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSearch_KeyDown);
            this.TxtSearch.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSearch_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(304, 27);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(46, 15);
            this.label2.TabIndex = 18;
            this.label2.Text = "Search";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(626, 17);
            this.button1.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(100, 34);
            this.button1.TabIndex = 19;
            this.button1.Text = "&ShowAll";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // Report
            // 
            this.Report.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Report.Controls.Add(this.txtGrpCodeSrch);
            this.Report.Controls.Add(this.GrdRCustomer);
            this.Report.Controls.Add(this.Help);
            this.Report.Controls.Add(this.label29);
            this.Report.Controls.Add(this.BtnExport);
            this.Report.Controls.Add(this.BtnRefresh);
            this.Report.Controls.Add(this.BtnProcess);
            this.Report.Location = new System.Drawing.Point(4, 22);
            this.Report.Name = "Report";
            this.Report.Size = new System.Drawing.Size(1085, 434);
            this.Report.TabIndex = 8;
            this.Report.Text = "REPORT";
            // 
            // txtGrpCodeSrch
            // 
            this.txtGrpCodeSrch.BackColor = System.Drawing.Color.White;
            this.txtGrpCodeSrch.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtGrpCodeSrch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtGrpCodeSrch.Location = new System.Drawing.Point(106, 20);
            this.txtGrpCodeSrch.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtGrpCodeSrch.Name = "txtGrpCodeSrch";
            this.txtGrpCodeSrch.ReadOnly = true;
            this.txtGrpCodeSrch.Size = new System.Drawing.Size(178, 21);
            this.txtGrpCodeSrch.TabIndex = 242;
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
            this.GrdRCustomer.Location = new System.Drawing.Point(4, 50);
            this.GrdRCustomer.Name = "GrdRCustomer";
            this.GrdRCustomer.Rows.Count = 1;
            this.GrdRCustomer.Rows.DefaultSize = 20;
            this.GrdRCustomer.Size = new System.Drawing.Size(793, 302);
            this.GrdRCustomer.StyleInfo = resources.GetString("GrdRCustomer.StyleInfo");
            this.GrdRCustomer.TabIndex = 1;
            // 
            // Help
            // 
            this.Help.AutoSize = true;
            this.Help.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Help.ForeColor = System.Drawing.Color.Blue;
            this.Help.Location = new System.Drawing.Point(293, 23);
            this.Help.Name = "Help";
            this.Help.Size = new System.Drawing.Size(55, 15);
            this.Help.TabIndex = 241;
            this.Help.Text = "Press F1";
            this.Help.Visible = false;
            // 
            // label29
            // 
            this.label29.AutoSize = true;
            this.label29.Location = new System.Drawing.Point(28, 23);
            this.label29.Name = "label29";
            this.label29.Size = new System.Drawing.Size(72, 13);
            this.label29.TabIndex = 239;
            this.label29.Text = "Product Code";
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
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            // 
            // GrdWork
            // 
            this.GrdWork.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.GrdWork.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdWork.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdWork.ColumnHeadersHeight = 40;
            this.GrdWork.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdWork.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column1,
            this.Column4,
            this.Column5,
            this.Column6,
            this.Column7,
            this.Column8,
            this.Column9,
            this.Column12,
            this.Column10,
            this.Column13,
            this.Column11});
            this.GrdWork.GridColor = System.Drawing.Color.Black;
            this.GrdWork.Location = new System.Drawing.Point(7, 46);
            this.GrdWork.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrdWork.Name = "GrdWork";
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdWork.RowHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdWork.RowHeadersWidth = 70;
            dataGridViewCellStyle6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdWork.RowsDefaultCellStyle = dataGridViewCellStyle6;
            this.GrdWork.Size = new System.Drawing.Size(1066, 341);
            this.GrdWork.TabIndex = 3;
            this.GrdWork.Tag = "SSSSNNNOSOS";
            this.GrdWork.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdWork_CellDoubleClick);
            this.GrdWork.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdWork_CellEnter);
            this.GrdWork.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdWork_CellLeave);
            this.GrdWork.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdWork_RowsAdded);
            this.GrdWork.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdWork_RowsRemoved);
            this.GrdWork.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdWork_KeyDown);
            this.GrdWork.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdWork_KeyPress);
            // 
            // Column1
            // 
            this.Column1.HeaderText = "PartyCode";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            // 
            // Column4
            // 
            this.Column4.HeaderText = "Party Name";
            this.Column4.Name = "Column4";
            this.Column4.ReadOnly = true;
            this.Column4.Width = 150;
            // 
            // Column5
            // 
            this.Column5.HeaderText = "Item code";
            this.Column5.Name = "Column5";
            // 
            // Column6
            // 
            this.Column6.HeaderText = "Item Name";
            this.Column6.Name = "Column6";
            this.Column6.Width = 150;
            // 
            // Column7
            // 
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F0";
            this.Column7.DefaultCellStyle = dataGridViewCellStyle2;
            this.Column7.HeaderText = "Quantity";
            this.Column7.Name = "Column7";
            // 
            // Column8
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F0";
            this.Column8.DefaultCellStyle = dataGridViewCellStyle3;
            this.Column8.HeaderText = "Rate";
            this.Column8.Name = "Column8";
            // 
            // Column9
            // 
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle4.Format = "F0";
            this.Column9.DefaultCellStyle = dataGridViewCellStyle4;
            this.Column9.HeaderText = "Amount";
            this.Column9.Name = "Column9";
            this.Column9.ReadOnly = true;
            // 
            // Column12
            // 
            this.Column12.HeaderText = "CostHeadName";
            this.Column12.Name = "Column12";
            this.Column12.Visible = false;
            // 
            // Column10
            // 
            this.Column10.HeaderText = "CostHead";
            this.Column10.Name = "Column10";
            this.Column10.ReadOnly = true;
            // 
            // Column13
            // 
            this.Column13.HeaderText = "DepartName";
            this.Column13.Name = "Column13";
            this.Column13.Visible = false;
            // 
            // Column11
            // 
            this.Column11.HeaderText = "Department";
            this.Column11.Name = "Column11";
            this.Column11.ReadOnly = true;
            // 
            // GrdEWork
            // 
            this.GrdEWork.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle7.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle7.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle7.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle7.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle7.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEWork.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle7;
            this.GrdEWork.ColumnHeadersHeight = 40;
            this.GrdEWork.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdEWork.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn1,
            this.dataGridViewTextBoxColumn2,
            this.Column2,
            this.Column3});
            this.GrdEWork.GridColor = System.Drawing.Color.Black;
            this.GrdEWork.Location = new System.Drawing.Point(222, 56);
            this.GrdEWork.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrdEWork.Name = "GrdEWork";
            dataGridViewCellStyle10.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle10.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle10.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle10.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle10.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle10.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdEWork.RowHeadersDefaultCellStyle = dataGridViewCellStyle10;
            this.GrdEWork.RowHeadersWidth = 70;
            dataGridViewCellStyle11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdEWork.RowsDefaultCellStyle = dataGridViewCellStyle11;
            this.GrdEWork.Size = new System.Drawing.Size(626, 258);
            this.GrdEWork.TabIndex = 20;
            this.GrdEWork.Tag = "";
            this.GrdEWork.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdEWork_CellContentClick);
            // 
            // dataGridViewTextBoxColumn1
            // 
            dataGridViewCellStyle8.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.dataGridViewTextBoxColumn1.DefaultCellStyle = dataGridViewCellStyle8;
            this.dataGridViewTextBoxColumn1.HeaderText = "SL No";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 125;
            // 
            // dataGridViewTextBoxColumn2
            // 
            dataGridViewCellStyle9.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.dataGridViewTextBoxColumn2.DefaultCellStyle = dataGridViewCellStyle9;
            this.dataGridViewTextBoxColumn2.HeaderText = "SL Date";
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
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Delete";
            this.Column3.Image = ((System.Drawing.Image)(resources.GetObject("Column3.Image")));
            this.Column3.Name = "Column3";
            // 
            // frmAccountsExpense
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1092, 471);
            this.Controls.Add(this.TblCtrlExpense);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "frmAccountsExpense";
            this.Text = "Accounts Expenses Manual Entry";
            this.Load += new System.EventHandler(this.frmAccountsExpense_Load);
            this.TblCtrlExpense.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            this.Report.ResumeLayout(false);
            this.Report.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRCustomer)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdWork)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEWork)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TblCtrlExpense;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCan;
        private SWOT_MFG.DataGridViewEx GrdWork;
        private System.Windows.Forms.TabPage Edit;
        private SWOT_MFG.DataGridViewEx GrdEWork;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.TextBox TxtSearch;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.TextBox TxtRevDate;
        private System.Windows.Forms.TextBox TxtRevno;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox CmpMonth;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewImageColumn Column2;
        private System.Windows.Forms.DataGridViewImageColumn Column3;
        private System.Windows.Forms.TabPage Report;
        private System.Windows.Forms.TextBox txtGrpCodeSrch;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdRCustomer;
        private System.Windows.Forms.Label Help;
        private System.Windows.Forms.Label label29;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column5;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column6;
        private TNumEditDataGridViewColumn Column7;
        private TNumEditDataGridViewColumn Column8;
        private TNumEditDataGridViewColumn Column9;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column12;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column10;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column13;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column11;
    }
}