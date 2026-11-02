namespace SWOT_MFG
{
    partial class WorkCenter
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(WorkCenter));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle8 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TbctrlCus = new System.Windows.Forms.TabControl();
            this.ADD = new System.Windows.Forms.TabPage();
            this.checkBox1 = new System.Windows.Forms.CheckBox();
            this.Txtwarename = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.Txtware = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtUOMName = new System.Windows.Forms.TextBox();
            this.LblUOMName = new System.Windows.Forms.Label();
            this.TxtUOMCode = new System.Windows.Forms.TextBox();
            this.LblUOMCode = new System.Windows.Forms.Label();
            this.lblmantory = new System.Windows.Forms.Label();
            this.Btncancel = new System.Windows.Forms.Button();
            this.Btnsubmit = new System.Windows.Forms.Button();
            this.EDIT = new System.Windows.Forms.TabPage();
            this.button1 = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.Txtsearch = new System.Windows.Forms.TextBox();
            this.GrdWare = new SWOT_MFG.DataGridViewEx();
            this.WorkCenterCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.WorkCenterName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.WorkCenterCategoryName1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.WorkCenterCategoryCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column21 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column22 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Btnshowall = new System.Windows.Forms.Button();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.TbctrlCus.SuspendLayout();
            this.ADD.SuspendLayout();
            this.EDIT.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdWare)).BeginInit();
            this.SuspendLayout();
            // 
            // TbctrlCus
            // 
            this.TbctrlCus.Controls.Add(this.ADD);
            this.TbctrlCus.Controls.Add(this.EDIT);
            this.TbctrlCus.Location = new System.Drawing.Point(12, 2);
            this.TbctrlCus.Name = "TbctrlCus";
            this.TbctrlCus.SelectedIndex = 0;
            this.TbctrlCus.Size = new System.Drawing.Size(678, 245);
            this.TbctrlCus.TabIndex = 1;
            this.TbctrlCus.SelectedIndexChanged += new System.EventHandler(this.TbctrlCus_SelectedIndexChanged);
            this.TbctrlCus.TabIndexChanged += new System.EventHandler(this.TbctrlCus_TabIndexChanged);
            // 
            // ADD
            // 
            this.ADD.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ADD.Controls.Add(this.checkBox1);
            this.ADD.Controls.Add(this.Txtwarename);
            this.ADD.Controls.Add(this.label2);
            this.ADD.Controls.Add(this.Txtware);
            this.ADD.Controls.Add(this.label1);
            this.ADD.Controls.Add(this.LblS2);
            this.ADD.Controls.Add(this.LblS1);
            this.ADD.Controls.Add(this.TxtUOMName);
            this.ADD.Controls.Add(this.LblUOMName);
            this.ADD.Controls.Add(this.TxtUOMCode);
            this.ADD.Controls.Add(this.LblUOMCode);
            this.ADD.Controls.Add(this.lblmantory);
            this.ADD.Controls.Add(this.Btncancel);
            this.ADD.Controls.Add(this.Btnsubmit);
            this.ADD.Location = new System.Drawing.Point(4, 22);
            this.ADD.Name = "ADD";
            this.ADD.Padding = new System.Windows.Forms.Padding(3);
            this.ADD.Size = new System.Drawing.Size(670, 219);
            this.ADD.TabIndex = 0;
            this.ADD.Text = "ADD";
            this.ADD.Click += new System.EventHandler(this.ADD_Click);
            // 
            // checkBox1
            // 
            this.checkBox1.AutoSize = true;
            this.checkBox1.Location = new System.Drawing.Point(289, 43);
            this.checkBox1.Name = "checkBox1";
            this.checkBox1.Size = new System.Drawing.Size(48, 17);
            this.checkBox1.TabIndex = 197;
            this.checkBox1.Text = "New";
            this.checkBox1.UseVisualStyleBackColor = true;
            this.checkBox1.CheckedChanged += new System.EventHandler(this.checkBox1_CheckedChanged);
            // 
            // Txtwarename
            // 
            this.Txtwarename.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtwarename.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Txtwarename.Location = new System.Drawing.Point(487, 39);
            this.Txtwarename.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Txtwarename.MaxLength = 150;
            this.Txtwarename.Name = "Txtwarename";
            this.Txtwarename.Size = new System.Drawing.Size(170, 21);
            this.Txtwarename.TabIndex = 196;
            this.Txtwarename.Tag = "S UOM Name";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(361, 43);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(114, 15);
            this.label2.TabIndex = 195;
            this.label2.Text = "WorkCenter Name :";
            // 
            // Txtware
            // 
            this.Txtware.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtware.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Txtware.Location = new System.Drawing.Point(178, 40);
            this.Txtware.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Txtware.MaxLength = 6;
            this.Txtware.Name = "Txtware";
            this.Txtware.Size = new System.Drawing.Size(104, 21);
            this.Txtware.TabIndex = 194;
            this.Txtware.Tag = "S UOM Code";
            this.Txtware.TextChanged += new System.EventHandler(this.Txtware_TextChanged);
            this.Txtware.DoubleClick += new System.EventHandler(this.Txtware_DoubleClick);
            this.Txtware.Enter += new System.EventHandler(this.Txtware_Enter);
            this.Txtware.KeyDown += new System.Windows.Forms.KeyEventHandler(this.Txtware_KeyDown);
            this.Txtware.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Txtware_KeyPress);
            this.Txtware.Leave += new System.EventHandler(this.Txtware_Leave);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(65, 40);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(109, 15);
            this.label1.TabIndex = 193;
            this.label1.Text = "WorkCenter Code :";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(858, 23);
            this.LblS2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 192;
            this.LblS2.Text = "*";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(286, 17);
            this.LblS1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 190;
            this.LblS1.Text = "*";
            // 
            // TxtUOMName
            // 
            this.TxtUOMName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtUOMName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtUOMName.Location = new System.Drawing.Point(487, 15);
            this.TxtUOMName.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtUOMName.MaxLength = 150;
            this.TxtUOMName.Name = "TxtUOMName";
            this.TxtUOMName.ReadOnly = true;
            this.TxtUOMName.Size = new System.Drawing.Size(170, 21);
            this.TxtUOMName.TabIndex = 188;
            this.TxtUOMName.Tag = "S UOM Name";
            // 
            // LblUOMName
            // 
            this.LblUOMName.AutoSize = true;
            this.LblUOMName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblUOMName.Location = new System.Drawing.Point(310, 18);
            this.LblUOMName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblUOMName.Name = "LblUOMName";
            this.LblUOMName.Size = new System.Drawing.Size(165, 15);
            this.LblUOMName.TabIndex = 191;
            this.LblUOMName.Text = "WorkCenter Category Name :";
            // 
            // TxtUOMCode
            // 
            this.TxtUOMCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtUOMCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtUOMCode.Location = new System.Drawing.Point(178, 16);
            this.TxtUOMCode.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtUOMCode.MaxLength = 6;
            this.TxtUOMCode.Name = "TxtUOMCode";
            this.TxtUOMCode.Size = new System.Drawing.Size(104, 21);
            this.TxtUOMCode.TabIndex = 187;
            this.TxtUOMCode.Tag = "S Warehouse Category Code";
            this.TxtUOMCode.DoubleClick += new System.EventHandler(this.TxtUOMCode_DoubleClick);
            this.TxtUOMCode.Enter += new System.EventHandler(this.TxtUOMCode_Enter);
            this.TxtUOMCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtUOMCode_KeyDown);
            this.TxtUOMCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtUOMCode_KeyPress);
            this.TxtUOMCode.Leave += new System.EventHandler(this.TxtUOMCode_Leave);
            // 
            // LblUOMCode
            // 
            this.LblUOMCode.AutoSize = true;
            this.LblUOMCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblUOMCode.Location = new System.Drawing.Point(15, 17);
            this.LblUOMCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblUOMCode.Name = "LblUOMCode";
            this.LblUOMCode.Size = new System.Drawing.Size(160, 15);
            this.LblUOMCode.TabIndex = 189;
            this.LblUOMCode.Text = "WorkCenter Category Code :";
            // 
            // lblmantory
            // 
            this.lblmantory.AutoSize = true;
            this.lblmantory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblmantory.ForeColor = System.Drawing.Color.Blue;
            this.lblmantory.Location = new System.Drawing.Point(516, 144);
            this.lblmantory.Name = "lblmantory";
            this.lblmantory.Size = new System.Drawing.Size(109, 15);
            this.lblmantory.TabIndex = 186;
            this.lblmantory.Text = "* Mandatory Fields";
            // 
            // Btncancel
            // 
            this.Btncancel.BackColor = System.Drawing.Color.White;
            this.Btncancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btncancel.BackgroundImage")));
            this.Btncancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btncancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btncancel.ForeColor = System.Drawing.Color.White;
            this.Btncancel.Location = new System.Drawing.Point(339, 106);
            this.Btncancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Btncancel.Name = "Btncancel";
            this.Btncancel.Size = new System.Drawing.Size(76, 28);
            this.Btncancel.TabIndex = 182;
            this.Btncancel.Text = "&Cancel";
            this.Btncancel.UseVisualStyleBackColor = false;
            this.Btncancel.Click += new System.EventHandler(this.Btncancel_Click_1);
            // 
            // Btnsubmit
            // 
            this.Btnsubmit.BackColor = System.Drawing.Color.White;
            this.Btnsubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnsubmit.BackgroundImage")));
            this.Btnsubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnsubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnsubmit.ForeColor = System.Drawing.Color.White;
            this.Btnsubmit.Location = new System.Drawing.Point(255, 106);
            this.Btnsubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Btnsubmit.Name = "Btnsubmit";
            this.Btnsubmit.Size = new System.Drawing.Size(80, 28);
            this.Btnsubmit.TabIndex = 181;
            this.Btnsubmit.Text = "&Submit";
            this.Btnsubmit.UseVisualStyleBackColor = false;
            this.Btnsubmit.Click += new System.EventHandler(this.Btnsubmit_Click);
            // 
            // EDIT
            // 
            this.EDIT.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.EDIT.Controls.Add(this.button1);
            this.EDIT.Controls.Add(this.label3);
            this.EDIT.Controls.Add(this.label7);
            this.EDIT.Controls.Add(this.Txtsearch);
            this.EDIT.Controls.Add(this.GrdWare);
            this.EDIT.Controls.Add(this.Btnshowall);
            this.EDIT.Location = new System.Drawing.Point(4, 22);
            this.EDIT.Name = "EDIT";
            this.EDIT.Padding = new System.Windows.Forms.Padding(3);
            this.EDIT.Size = new System.Drawing.Size(670, 219);
            this.EDIT.TabIndex = 1;
            this.EDIT.Text = "EDIT";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(506, 10);
            this.button1.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 251;
            this.button1.Text = "Show &All";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(130, 16);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(109, 15);
            this.label3.TabIndex = 250;
            this.label3.Text = "WorkCenter Code :";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(417, 17);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(55, 15);
            this.label7.TabIndex = 249;
            this.label7.Text = "Press F1";
            // 
            // Txtsearch
            // 
            this.Txtsearch.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtsearch.Location = new System.Drawing.Point(245, 15);
            this.Txtsearch.Name = "Txtsearch";
            this.Txtsearch.Size = new System.Drawing.Size(151, 20);
            this.Txtsearch.TabIndex = 19;
            this.Txtsearch.TextChanged += new System.EventHandler(this.Txtsearch_TextChanged);
            this.Txtsearch.DoubleClick += new System.EventHandler(this.Txtsearch_DoubleClick);
            this.Txtsearch.Enter += new System.EventHandler(this.Txtsearch_Enter);
            this.Txtsearch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.Txtsearch_KeyDown);
            this.Txtsearch.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Txtsearch_KeyPress);
            this.Txtsearch.Leave += new System.EventHandler(this.Txtsearch_Leave);
            // 
            // GrdWare
            // 
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdWare.AlternatingRowsDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdWare.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.Color.WhiteSmoke;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold);
            dataGridViewCellStyle2.ForeColor = System.Drawing.Color.WhiteSmoke;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.Color.WhiteSmoke;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdWare.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdWare.ColumnHeadersHeight = 45;
            this.GrdWare.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdWare.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.WorkCenterCode,
            this.WorkCenterName,
            this.WorkCenterCategoryName1,
            this.WorkCenterCategoryCode,
            this.Column21,
            this.Column22});
            this.GrdWare.GridColor = System.Drawing.Color.Black;
            this.GrdWare.Location = new System.Drawing.Point(9, 45);
            this.GrdWare.Name = "GrdWare";
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold);
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdWare.RowHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdWare.RowHeadersWidth = 75;
            dataGridViewCellStyle6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdWare.RowsDefaultCellStyle = dataGridViewCellStyle6;
            this.GrdWare.Size = new System.Drawing.Size(654, 172);
            this.GrdWare.TabIndex = 17;
            this.GrdWare.Tag = "";
            this.GrdWare.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdWare_CellContentClick);
            this.GrdWare.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdWare_RowsAdded);
            this.GrdWare.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdWare_RowsRemoved);
            // 
            // WorkCenterCode
            // 
            this.WorkCenterCode.HeaderText = "WorkCenter Code";
            this.WorkCenterCode.Name = "WorkCenterCode";
            // 
            // WorkCenterName
            // 
            this.WorkCenterName.HeaderText = "WorkCenter Name";
            this.WorkCenterName.Name = "WorkCenterName";
            this.WorkCenterName.Width = 200;
            // 
            // WorkCenterCategoryName1
            // 
            this.WorkCenterCategoryName1.HeaderText = "WorkCenter Category  Name";
            this.WorkCenterCategoryName1.Name = "WorkCenterCategoryName1";
            this.WorkCenterCategoryName1.ReadOnly = true;
            this.WorkCenterCategoryName1.Width = 180;
            // 
            // WorkCenterCategoryCode
            // 
            this.WorkCenterCategoryCode.HeaderText = "WorkCenter Category Code";
            this.WorkCenterCategoryCode.Name = "WorkCenterCategoryCode";
            this.WorkCenterCategoryCode.Visible = false;
            // 
            // Column21
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle3.Format = "F2";
            dataGridViewCellStyle3.NullValue = ((object)(resources.GetObject("dataGridViewCellStyle3.NullValue")));
            this.Column21.DefaultCellStyle = dataGridViewCellStyle3;
            this.Column21.HeaderText = "Edit ";
            this.Column21.Image = ((System.Drawing.Image)(resources.GetObject("Column21.Image")));
            this.Column21.Name = "Column21";
            this.Column21.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column21.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            this.Column21.Width = 60;
            // 
            // Column22
            // 
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle4.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle4.Format = "F2";
            dataGridViewCellStyle4.NullValue = ((object)(resources.GetObject("dataGridViewCellStyle4.NullValue")));
            this.Column22.DefaultCellStyle = dataGridViewCellStyle4;
            this.Column22.HeaderText = "Delete";
            this.Column22.Image = ((System.Drawing.Image)(resources.GetObject("Column22.Image")));
            this.Column22.Name = "Column22";
            this.Column22.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column22.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            this.Column22.Width = 60;
            // 
            // Btnshowall
            // 
            this.Btnshowall.BackColor = System.Drawing.Color.White;
            this.Btnshowall.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnshowall.BackgroundImage")));
            this.Btnshowall.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnshowall.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnshowall.ForeColor = System.Drawing.Color.White;
            this.Btnshowall.Location = new System.Drawing.Point(506, 12);
            this.Btnshowall.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Btnshowall.Name = "Btnshowall";
            this.Btnshowall.Size = new System.Drawing.Size(0, 0);
            this.Btnshowall.TabIndex = 39;
            this.Btnshowall.Text = "Show &All";
            this.Btnshowall.UseVisualStyleBackColor = false;
            this.Btnshowall.Click += new System.EventHandler(this.Btnshowall_Click);
            // 
            // dataGridViewImageColumn1
            // 
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle7.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle7.Format = "F2";
            dataGridViewCellStyle7.NullValue = ((object)(resources.GetObject("dataGridViewCellStyle7.NullValue")));
            this.dataGridViewImageColumn1.DefaultCellStyle = dataGridViewCellStyle7;
            this.dataGridViewImageColumn1.HeaderText = "Edit ";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // dataGridViewImageColumn2
            // 
            dataGridViewCellStyle8.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle8.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle8.Format = "F2";
            dataGridViewCellStyle8.NullValue = ((object)(resources.GetObject("dataGridViewCellStyle8.NullValue")));
            this.dataGridViewImageColumn2.DefaultCellStyle = dataGridViewCellStyle8;
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // WorkCenter
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(685, 248);
            this.Controls.Add(this.TbctrlCus);
            this.Name = "WorkCenter";
            this.Text = "Work Center";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.Warehouse_FormClosing);
            this.Load += new System.EventHandler(this.WorkCenter_Load_1);
            this.TbctrlCus.ResumeLayout(false);
            this.ADD.ResumeLayout(false);
            this.ADD.PerformLayout();
            this.EDIT.ResumeLayout(false);
            this.EDIT.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdWare)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbctrlCus;
        private System.Windows.Forms.TabPage ADD;
        private System.Windows.Forms.Label lblmantory;
        private System.Windows.Forms.Button Btncancel;
        private System.Windows.Forms.Button Btnsubmit;
        private System.Windows.Forms.TabPage EDIT;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Button Btnshowall;
        private System.Windows.Forms.TextBox Txtsearch;
        private SWOT_MFG.DataGridViewEx GrdWare;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TextBox TxtUOMName;
        private System.Windows.Forms.Label LblUOMName;
        private System.Windows.Forms.TextBox TxtUOMCode;
        private System.Windows.Forms.Label LblUOMCode;
        private System.Windows.Forms.TextBox Txtwarename;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox Txtware;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.DataGridViewTextBoxColumn WorkCenterCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn WorkCenterName;
        private System.Windows.Forms.DataGridViewTextBoxColumn WorkCenterCategoryName1;
        private System.Windows.Forms.DataGridViewTextBoxColumn WorkCenterCategoryCode;
        private System.Windows.Forms.DataGridViewImageColumn Column21;
        private System.Windows.Forms.DataGridViewImageColumn Column22;
        private System.Windows.Forms.CheckBox checkBox1;
    }
}