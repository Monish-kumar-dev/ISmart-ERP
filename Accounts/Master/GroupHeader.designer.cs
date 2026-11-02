namespace SWOT_MFG
{
    partial class GroupHeader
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(GroupHeader));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TbCtrlAccountCategory = new System.Windows.Forms.TabControl();
            this.GrpSchedule = new System.Windows.Forms.TabPage();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.txtUnderGroupName = new System.Windows.Forms.TextBox();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.listCategory = new System.Windows.Forms.ListBox();
            this.lblSchDescription = new System.Windows.Forms.Label();
            this.txtScheduleDescription = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.lblSchedule = new System.Windows.Forms.Label();
            this.txtUnderSchedule = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.lblMainGroup = new System.Windows.Forms.Label();
            this.txtMainGroup = new System.Windows.Forms.TextBox();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.lblGroupHeaderName = new System.Windows.Forms.Label();
            this.lblFallsundername = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.txtGroupHeaderName = new System.Windows.Forms.TextBox();
            this.txtFallsUnder = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdAccCategory = new SWOT_MFG.DataGridViewEx();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DepartmentName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.lblFallsUnder = new System.Windows.Forms.Label();
            this.txtsGroupHeader = new System.Windows.Forms.TextBox();
            this.LblEditF1 = new System.Windows.Forms.Label();
            this.TbCtrlAccountCategory.SuspendLayout();
            this.GrpSchedule.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAccCategory)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlAccountCategory
            // 
            this.TbCtrlAccountCategory.Controls.Add(this.GrpSchedule);
            this.TbCtrlAccountCategory.Controls.Add(this.Edit);
            this.TbCtrlAccountCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlAccountCategory.Location = new System.Drawing.Point(-4, -3);
            this.TbCtrlAccountCategory.Margin = new System.Windows.Forms.Padding(4);
            this.TbCtrlAccountCategory.Name = "TbCtrlAccountCategory";
            this.TbCtrlAccountCategory.SelectedIndex = 0;
            this.TbCtrlAccountCategory.Size = new System.Drawing.Size(715, 525);
            this.TbCtrlAccountCategory.TabIndex = 2;
            this.TbCtrlAccountCategory.SelectedIndexChanged += new System.EventHandler(this.TbCtrlAccountCategory_SelectedIndexChanged);
            // 
            // GrpSchedule
            // 
            this.GrpSchedule.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.GrpSchedule.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.GrpSchedule.Controls.Add(this.TxtEntryNo);
            this.GrpSchedule.Controls.Add(this.label3);
            this.GrpSchedule.Controls.Add(this.label4);
            this.GrpSchedule.Controls.Add(this.txtUnderGroupName);
            this.GrpSchedule.Controls.Add(this.groupBox1);
            this.GrpSchedule.Controls.Add(this.lblSchDescription);
            this.GrpSchedule.Controls.Add(this.txtScheduleDescription);
            this.GrpSchedule.Controls.Add(this.label2);
            this.GrpSchedule.Controls.Add(this.lblSchedule);
            this.GrpSchedule.Controls.Add(this.txtUnderSchedule);
            this.GrpSchedule.Controls.Add(this.label1);
            this.GrpSchedule.Controls.Add(this.lblMainGroup);
            this.GrpSchedule.Controls.Add(this.txtMainGroup);
            this.GrpSchedule.Controls.Add(this.LblMandatory);
            this.GrpSchedule.Controls.Add(this.lblGroupHeaderName);
            this.GrpSchedule.Controls.Add(this.lblFallsundername);
            this.GrpSchedule.Controls.Add(this.BtnCancel);
            this.GrpSchedule.Controls.Add(this.BtnSubmit);
            this.GrpSchedule.Controls.Add(this.txtGroupHeaderName);
            this.GrpSchedule.Controls.Add(this.txtFallsUnder);
            this.GrpSchedule.Controls.Add(this.LblS1);
            this.GrpSchedule.Location = new System.Drawing.Point(4, 24);
            this.GrpSchedule.Margin = new System.Windows.Forms.Padding(4);
            this.GrpSchedule.Name = "GrpSchedule";
            this.GrpSchedule.Padding = new System.Windows.Forms.Padding(4);
            this.GrpSchedule.Size = new System.Drawing.Size(707, 497);
            this.GrpSchedule.TabIndex = 0;
            this.GrpSchedule.Text = "Add";
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryNo.Location = new System.Drawing.Point(151, 243);
            this.TxtEntryNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtEntryNo.MaxLength = 75;
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(205, 21);
            this.TxtEntryNo.TabIndex = 22;
            this.TxtEntryNo.Tag = "";
            this.TxtEntryNo.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(106, 246);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(42, 15);
            this.label3.TabIndex = 21;
            this.label3.Text = "Code :";
            this.label3.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(20, 55);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(128, 15);
            this.label4.TabIndex = 20;
            this.label4.Text = "Under Group Header :";
            // 
            // txtUnderGroupName
            // 
            this.txtUnderGroupName.BackColor = System.Drawing.SystemColors.Window;
            this.txtUnderGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtUnderGroupName.Location = new System.Drawing.Point(151, 53);
            this.txtUnderGroupName.Margin = new System.Windows.Forms.Padding(4);
            this.txtUnderGroupName.MaxLength = 100;
            this.txtUnderGroupName.Name = "txtUnderGroupName";
            this.txtUnderGroupName.ReadOnly = true;
            this.txtUnderGroupName.Size = new System.Drawing.Size(205, 21);
            this.txtUnderGroupName.TabIndex = 19;
            this.txtUnderGroupName.Tag = "";
            this.txtUnderGroupName.TextChanged += new System.EventHandler(this.txtUnderGroupName_TextChanged);
            this.txtUnderGroupName.DoubleClick += new System.EventHandler(this.txtUnderGroupName_DoubleClick);
            this.txtUnderGroupName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtUnderGroupName_KeyDown);
            this.txtUnderGroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtUnderGroupName_KeyPress);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.listCategory);
            this.groupBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox1.Location = new System.Drawing.Point(404, 8);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(283, 464);
            this.groupBox1.TabIndex = 18;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Schedule";
            // 
            // listCategory
            // 
            this.listCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.listCategory.FormattingEnabled = true;
            this.listCategory.ItemHeight = 15;
            this.listCategory.Location = new System.Drawing.Point(12, 20);
            this.listCategory.Margin = new System.Windows.Forms.Padding(4);
            this.listCategory.Name = "listCategory";
            this.listCategory.Size = new System.Drawing.Size(261, 424);
            this.listCategory.TabIndex = 10;
            this.listCategory.SelectedIndexChanged += new System.EventHandler(this.listCategory_SelectedIndexChanged);
            this.listCategory.DoubleClick += new System.EventHandler(this.listCategory_DoubleClick);
            // 
            // lblSchDescription
            // 
            this.lblSchDescription.AutoSize = true;
            this.lblSchDescription.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblSchDescription.Location = new System.Drawing.Point(18, 164);
            this.lblSchDescription.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblSchDescription.Name = "lblSchDescription";
            this.lblSchDescription.Size = new System.Drawing.Size(130, 15);
            this.lblSchDescription.TabIndex = 17;
            this.lblSchDescription.Text = "Schedule Description :";
            this.lblSchDescription.Visible = false;
            // 
            // txtScheduleDescription
            // 
            this.txtScheduleDescription.BackColor = System.Drawing.SystemColors.Window;
            this.txtScheduleDescription.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtScheduleDescription.Location = new System.Drawing.Point(151, 162);
            this.txtScheduleDescription.Margin = new System.Windows.Forms.Padding(4);
            this.txtScheduleDescription.MaxLength = 100;
            this.txtScheduleDescription.Name = "txtScheduleDescription";
            this.txtScheduleDescription.ReadOnly = true;
            this.txtScheduleDescription.Size = new System.Drawing.Size(205, 21);
            this.txtScheduleDescription.TabIndex = 6;
            this.txtScheduleDescription.Tag = "";
            this.txtScheduleDescription.Visible = false;
            this.txtScheduleDescription.Enter += new System.EventHandler(this.txtScheduleDescription_Enter);
            this.txtScheduleDescription.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtScheduleDescription_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(359, 108);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 15;
            this.label2.Text = "*";
            // 
            // lblSchedule
            // 
            this.lblSchedule.AutoSize = true;
            this.lblSchedule.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblSchedule.Location = new System.Drawing.Point(46, 109);
            this.lblSchedule.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblSchedule.Name = "lblSchedule";
            this.lblSchedule.Size = new System.Drawing.Size(102, 15);
            this.lblSchedule.TabIndex = 14;
            this.lblSchedule.Text = "Under Schedule :";
            // 
            // txtUnderSchedule
            // 
            this.txtUnderSchedule.BackColor = System.Drawing.SystemColors.Window;
            this.txtUnderSchedule.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtUnderSchedule.Location = new System.Drawing.Point(151, 107);
            this.txtUnderSchedule.Margin = new System.Windows.Forms.Padding(4);
            this.txtUnderSchedule.MaxLength = 100;
            this.txtUnderSchedule.Name = "txtUnderSchedule";
            this.txtUnderSchedule.ReadOnly = true;
            this.txtUnderSchedule.Size = new System.Drawing.Size(205, 21);
            this.txtUnderSchedule.TabIndex = 2;
            this.txtUnderSchedule.Tag = "S Under Schedule";
            this.txtUnderSchedule.Enter += new System.EventHandler(this.txtUnderSchedule_Enter);
            this.txtUnderSchedule.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtUnderSchedule_KeyPress);
            this.txtUnderSchedule.Validated += new System.EventHandler(this.txtUnderSchedule_Validated);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(359, 81);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 12;
            this.label1.Text = "*";
            // 
            // lblMainGroup
            // 
            this.lblMainGroup.AutoSize = true;
            this.lblMainGroup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblMainGroup.Location = new System.Drawing.Point(56, 82);
            this.lblMainGroup.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblMainGroup.Name = "lblMainGroup";
            this.lblMainGroup.Size = new System.Drawing.Size(92, 15);
            this.lblMainGroup.TabIndex = 11;
            this.lblMainGroup.Text = "Main Category :";
            // 
            // txtMainGroup
            // 
            this.txtMainGroup.BackColor = System.Drawing.SystemColors.Window;
            this.txtMainGroup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtMainGroup.Location = new System.Drawing.Point(151, 80);
            this.txtMainGroup.Margin = new System.Windows.Forms.Padding(4);
            this.txtMainGroup.MaxLength = 100;
            this.txtMainGroup.Name = "txtMainGroup";
            this.txtMainGroup.ReadOnly = true;
            this.txtMainGroup.Size = new System.Drawing.Size(205, 21);
            this.txtMainGroup.TabIndex = 1;
            this.txtMainGroup.Tag = "S Main Category";
            this.txtMainGroup.Enter += new System.EventHandler(this.txtMainGroup_Enter);
            this.txtMainGroup.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtMainGroup_KeyPress);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(520, 476);
            this.LblMandatory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // lblGroupHeaderName
            // 
            this.lblGroupHeaderName.AutoSize = true;
            this.lblGroupHeaderName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblGroupHeaderName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.lblGroupHeaderName.Location = new System.Drawing.Point(20, 28);
            this.lblGroupHeaderName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblGroupHeaderName.Name = "lblGroupHeaderName";
            this.lblGroupHeaderName.Size = new System.Drawing.Size(128, 15);
            this.lblGroupHeaderName.TabIndex = 4;
            this.lblGroupHeaderName.Text = "Group Header Name :";
            // 
            // lblFallsundername
            // 
            this.lblFallsundername.AutoSize = true;
            this.lblFallsundername.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblFallsundername.Location = new System.Drawing.Point(18, 136);
            this.lblFallsundername.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblFallsundername.Name = "lblFallsundername";
            this.lblFallsundername.Size = new System.Drawing.Size(130, 15);
            this.lblFallsundername.TabIndex = 6;
            this.lblFallsundername.Text = "Schedule Description :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(228, 432);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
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
            this.BtnSubmit.Location = new System.Drawing.Point(128, 432);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 4;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // txtGroupHeaderName
            // 
            this.txtGroupHeaderName.BackColor = System.Drawing.SystemColors.Window;
            this.txtGroupHeaderName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtGroupHeaderName.Location = new System.Drawing.Point(151, 27);
            this.txtGroupHeaderName.Margin = new System.Windows.Forms.Padding(4);
            this.txtGroupHeaderName.MaxLength = 75;
            this.txtGroupHeaderName.Name = "txtGroupHeaderName";
            this.txtGroupHeaderName.Size = new System.Drawing.Size(205, 21);
            this.txtGroupHeaderName.TabIndex = 0;
            this.txtGroupHeaderName.Tag = "S Group Header Name";
            this.txtGroupHeaderName.TextChanged += new System.EventHandler(this.txtGroupHeaderName_TextChanged);
            this.txtGroupHeaderName.Enter += new System.EventHandler(this.txtGroupHeaderName_Enter);
            this.txtGroupHeaderName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtGroupHeaderName_KeyPress);
            this.txtGroupHeaderName.Validated += new System.EventHandler(this.txtGroupHeaderName_Validated);
            // 
            // txtFallsUnder
            // 
            this.txtFallsUnder.BackColor = System.Drawing.SystemColors.Window;
            this.txtFallsUnder.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtFallsUnder.Location = new System.Drawing.Point(151, 134);
            this.txtFallsUnder.Margin = new System.Windows.Forms.Padding(4);
            this.txtFallsUnder.MaxLength = 100;
            this.txtFallsUnder.Name = "txtFallsUnder";
            this.txtFallsUnder.ReadOnly = true;
            this.txtFallsUnder.Size = new System.Drawing.Size(205, 21);
            this.txtFallsUnder.TabIndex = 3;
            this.txtFallsUnder.Tag = "";
            this.txtFallsUnder.Enter += new System.EventHandler(this.txtFallsUnder_Enter);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(359, 27);
            this.LblS1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Edit.Controls.Add(this.GrdAccCategory);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.lblFallsUnder);
            this.Edit.Controls.Add(this.txtsGroupHeader);
            this.Edit.Controls.Add(this.LblEditF1);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(4);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(4);
            this.Edit.Size = new System.Drawing.Size(707, 497);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // GrdAccCategory
            // 
            this.GrdAccCategory.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdAccCategory.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdAccCategory.ColumnHeadersHeight = 40;
            this.GrdAccCategory.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdAccCategory.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentCode,
            this.DepartmentName,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdAccCategory.GridColor = System.Drawing.Color.Black;
            this.GrdAccCategory.Location = new System.Drawing.Point(48, 58);
            this.GrdAccCategory.Margin = new System.Windows.Forms.Padding(4);
            this.GrdAccCategory.Name = "GrdAccCategory";
            this.GrdAccCategory.RowHeadersWidth = 70;
            this.GrdAccCategory.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdAccCategory.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdAccCategory.Size = new System.Drawing.Size(636, 380);
            this.GrdAccCategory.TabIndex = 1;
            this.GrdAccCategory.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdAccCategory_CellContentClick);
            this.GrdAccCategory.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdAccCategory_RowsAdded);
            this.GrdAccCategory.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdAccCategory_RowsRemoved);
            // 
            // DepartmentCode
            // 
            this.DepartmentCode.HeaderText = "Group Header Name";
            this.DepartmentCode.Name = "DepartmentCode";
            this.DepartmentCode.ReadOnly = true;
            this.DepartmentCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentCode.Width = 180;
            // 
            // DepartmentName
            // 
            this.DepartmentName.HeaderText = "Main Group";
            this.DepartmentName.Name = "DepartmentName";
            this.DepartmentName.ReadOnly = true;
            this.DepartmentName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentName.Width = 180;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEdit.ToolTipText = "Edit";
            this.GrdEdit.Width = 80;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDelete.ToolTipText = "Delete";
            this.GrdDelete.Width = 80;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(491, 6);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Sho&w All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // lblFallsUnder
            // 
            this.lblFallsUnder.AutoSize = true;
            this.lblFallsUnder.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblFallsUnder.Location = new System.Drawing.Point(45, 16);
            this.lblFallsUnder.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblFallsUnder.Name = "lblFallsUnder";
            this.lblFallsUnder.Size = new System.Drawing.Size(117, 15);
            this.lblFallsUnder.TabIndex = 3;
            this.lblFallsUnder.Text = "Group Head Name :";
            // 
            // txtsGroupHeader
            // 
            this.txtsGroupHeader.BackColor = System.Drawing.SystemColors.Window;
            this.txtsGroupHeader.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtsGroupHeader.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtsGroupHeader.Location = new System.Drawing.Point(165, 13);
            this.txtsGroupHeader.Margin = new System.Windows.Forms.Padding(4);
            this.txtsGroupHeader.MaxLength = 50;
            this.txtsGroupHeader.Name = "txtsGroupHeader";
            this.txtsGroupHeader.Size = new System.Drawing.Size(146, 21);
            this.txtsGroupHeader.TabIndex = 0;
            this.txtsGroupHeader.Tag = "";
            this.txtsGroupHeader.TextChanged += new System.EventHandler(this.txtsGroupHeader_TextChanged);
            this.txtsGroupHeader.DoubleClick += new System.EventHandler(this.txtsGroupHeader_DoubleClick);
            this.txtsGroupHeader.Enter += new System.EventHandler(this.txtsGroupHeader_Enter);
            this.txtsGroupHeader.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtsGroupHeader_KeyDown);
            this.txtsGroupHeader.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtsGroupHeader_KeyPress);
            this.txtsGroupHeader.Leave += new System.EventHandler(this.txtsGroupHeader_Leave);
            // 
            // LblEditF1
            // 
            this.LblEditF1.AutoSize = true;
            this.LblEditF1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEditF1.ForeColor = System.Drawing.Color.Blue;
            this.LblEditF1.Location = new System.Drawing.Point(315, 15);
            this.LblEditF1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEditF1.Name = "LblEditF1";
            this.LblEditF1.Size = new System.Drawing.Size(105, 15);
            this.LblEditF1.TabIndex = 4;
            this.LblEditF1.Text = "Press F1 For Help";
            this.LblEditF1.Visible = false;
            // 
            // GroupHeader
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(710, 522);
            this.Controls.Add(this.TbCtrlAccountCategory);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "GroupHeader";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Group Header";
            this.Activated += new System.EventHandler(this.GroupHeader_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.GroupHeader_FormClosing);
            this.Load += new System.EventHandler(this.GroupHeader_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GroupHeader_KeyPress);
            this.TbCtrlAccountCategory.ResumeLayout(false);
            this.GrpSchedule.ResumeLayout(false);
            this.GrpSchedule.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAccCategory)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlAccountCategory;
        private System.Windows.Forms.TabPage GrpSchedule;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label lblGroupHeaderName;
        private System.Windows.Forms.Label lblFallsundername;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox txtGroupHeaderName;
        private System.Windows.Forms.TextBox txtFallsUnder;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TabPage Edit;
        private DataGridViewEx GrdAccCategory;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label lblFallsUnder;
        private System.Windows.Forms.TextBox txtsGroupHeader;
        private System.Windows.Forms.Label LblEditF1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label lblMainGroup;
        private System.Windows.Forms.TextBox txtMainGroup;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label lblSchedule;
        private System.Windows.Forms.TextBox txtUnderSchedule;
        private System.Windows.Forms.Label lblSchDescription;
        private System.Windows.Forms.TextBox txtScheduleDescription;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.ListBox listCategory;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox txtUnderGroupName;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentName;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Label label3;
    }
}