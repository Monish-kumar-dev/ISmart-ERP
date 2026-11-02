namespace SWOT_MFG
{
    partial class FrmChangeSubGroup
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmChangeSubGroup));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.label2 = new System.Windows.Forms.Label();
            this.LblF1Help = new System.Windows.Forms.Label();
            this.LblSubGroupNameNew = new System.Windows.Forms.Label();
            this.TxtSubGroupNameNew = new System.Windows.Forms.TextBox();
            this.TxtAccountName = new System.Windows.Forms.TextBox();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblDepartmentCode = new System.Windows.Forms.Label();
            this.LblSubGroupNameExist = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtAccountCode = new System.Windows.Forms.TextBox();
            this.TxtSubGroupNameExist = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSDepartmentCode = new System.Windows.Forms.Label();
            this.TxtSSubGroupName = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrdAdd = new System.Windows.Forms.GroupBox();
            this.label7 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.txtSchCategoryNew = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.txtMainGroupNew = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.txtMainGroupExist = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.txtSchCategoryExist = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.GrdSubGroup = new SWOT_MFG.DataGridViewEx();
            this.DepartmentName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GroupName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ScheduleCategory = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSubGroup)).BeginInit();
            this.SuspendLayout();
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(556, 18);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(93, 15);
            this.label2.TabIndex = 13;
            this.label2.Text = "Account Name :";
            // 
            // LblF1Help
            // 
            this.LblF1Help.AutoSize = true;
            this.LblF1Help.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF1Help.ForeColor = System.Drawing.Color.Blue;
            this.LblF1Help.Location = new System.Drawing.Point(317, 18);
            this.LblF1Help.Name = "LblF1Help";
            this.LblF1Help.Size = new System.Drawing.Size(105, 15);
            this.LblF1Help.TabIndex = 12;
            this.LblF1Help.Text = "Press F1 For Help";
            this.LblF1Help.Visible = false;
            // 
            // LblSubGroupNameNew
            // 
            this.LblSubGroupNameNew.AutoSize = true;
            this.LblSubGroupNameNew.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSubGroupNameNew.Location = new System.Drawing.Point(529, 46);
            this.LblSubGroupNameNew.Name = "LblSubGroupNameNew";
            this.LblSubGroupNameNew.Size = new System.Drawing.Size(120, 15);
            this.LblSubGroupNameNew.TabIndex = 11;
            this.LblSubGroupNameNew.Tag = "S Group Name (New)";
            this.LblSubGroupNameNew.Text = "Group Name (New) :";
            // 
            // TxtSubGroupNameNew
            // 
            this.TxtSubGroupNameNew.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSubGroupNameNew.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubGroupNameNew.Location = new System.Drawing.Point(651, 45);
            this.TxtSubGroupNameNew.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSubGroupNameNew.MaxLength = 100;
            this.TxtSubGroupNameNew.Name = "TxtSubGroupNameNew";
            this.TxtSubGroupNameNew.Size = new System.Drawing.Size(298, 21);
            this.TxtSubGroupNameNew.TabIndex = 10;
            this.TxtSubGroupNameNew.Tag = "";
            this.TxtSubGroupNameNew.TextChanged += new System.EventHandler(this.TxtSubGroupNameNew_TextChanged);
            this.TxtSubGroupNameNew.DoubleClick += new System.EventHandler(this.TxtSubGroupNameNew_DoubleClick);
            this.TxtSubGroupNameNew.Enter += new System.EventHandler(this.TxtSubGroupNameNew_Enter);
            this.TxtSubGroupNameNew.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSubGroupNameNew_KeyDown);
            this.TxtSubGroupNameNew.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSubGroupNameNew_KeyPress);
            this.TxtSubGroupNameNew.Leave += new System.EventHandler(this.TxtSubGroupNameNew_Leave);
            // 
            // TxtAccountName
            // 
            this.TxtAccountName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountName.Location = new System.Drawing.Point(651, 17);
            this.TxtAccountName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountName.MaxLength = 50;
            this.TxtAccountName.Name = "TxtAccountName";
            this.TxtAccountName.Size = new System.Drawing.Size(224, 21);
            this.TxtAccountName.TabIndex = 9;
            this.TxtAccountName.Tag = "";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(809, 168);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // LblDepartmentCode
            // 
            this.LblDepartmentCode.AutoSize = true;
            this.LblDepartmentCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDepartmentCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblDepartmentCode.Location = new System.Drawing.Point(91, 18);
            this.LblDepartmentCode.Name = "LblDepartmentCode";
            this.LblDepartmentCode.Size = new System.Drawing.Size(88, 15);
            this.LblDepartmentCode.TabIndex = 4;
            this.LblDepartmentCode.Text = "Account Code :";
            // 
            // LblSubGroupNameExist
            // 
            this.LblSubGroupNameExist.AutoSize = true;
            this.LblSubGroupNameExist.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSubGroupNameExist.Location = new System.Drawing.Point(41, 46);
            this.LblSubGroupNameExist.Name = "LblSubGroupNameExist";
            this.LblSubGroupNameExist.Size = new System.Drawing.Size(138, 15);
            this.LblSubGroupNameExist.TabIndex = 6;
            this.LblSubGroupNameExist.Text = "Group Name (Existing) :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(488, 149);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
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
            this.BtnSubmit.Location = new System.Drawing.Point(388, 149);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtAccountCode
            // 
            this.TxtAccountCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountCode.Location = new System.Drawing.Point(181, 17);
            this.TxtAccountCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountCode.MaxLength = 50;
            this.TxtAccountCode.Name = "TxtAccountCode";
            this.TxtAccountCode.Size = new System.Drawing.Size(110, 21);
            this.TxtAccountCode.TabIndex = 0;
            this.TxtAccountCode.Tag = "S Account Code";
            this.TxtAccountCode.DoubleClick += new System.EventHandler(this.TxtAccountCode_DoubleClick);
            this.TxtAccountCode.Enter += new System.EventHandler(this.TxtAccountCode_Enter);
            this.TxtAccountCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtAccountCode_KeyDown);
            this.TxtAccountCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtAccountCode_KeyPress);
            this.TxtAccountCode.Leave += new System.EventHandler(this.TxtAccountCode_Leave);
            // 
            // TxtSubGroupNameExist
            // 
            this.TxtSubGroupNameExist.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSubGroupNameExist.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubGroupNameExist.Location = new System.Drawing.Point(181, 45);
            this.TxtSubGroupNameExist.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSubGroupNameExist.MaxLength = 100;
            this.TxtSubGroupNameExist.Name = "TxtSubGroupNameExist";
            this.TxtSubGroupNameExist.Size = new System.Drawing.Size(298, 21);
            this.TxtSubGroupNameExist.TabIndex = 1;
            this.TxtSubGroupNameExist.Tag = "S  Group Name Existing";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(294, 18);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(789, 15);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Sho&w All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSDepartmentCode
            // 
            this.LblSDepartmentCode.AutoSize = true;
            this.LblSDepartmentCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDepartmentCode.Location = new System.Drawing.Point(89, 21);
            this.LblSDepartmentCode.Name = "LblSDepartmentCode";
            this.LblSDepartmentCode.Size = new System.Drawing.Size(88, 15);
            this.LblSDepartmentCode.TabIndex = 3;
            this.LblSDepartmentCode.Text = "Account Code :";
            // 
            // TxtSSubGroupName
            // 
            this.TxtSSubGroupName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSSubGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSSubGroupName.Location = new System.Drawing.Point(180, 19);
            this.TxtSSubGroupName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSSubGroupName.MaxLength = 50;
            this.TxtSSubGroupName.Name = "TxtSSubGroupName";
            this.TxtSSubGroupName.Size = new System.Drawing.Size(111, 21);
            this.TxtSSubGroupName.TabIndex = 0;
            this.TxtSSubGroupName.Tag = "";
            this.TxtSSubGroupName.TextChanged += new System.EventHandler(this.TxtSSubGroupName_TextChanged);
            this.TxtSSubGroupName.DoubleClick += new System.EventHandler(this.TxtSSubGroupName_DoubleClick);
            this.TxtSSubGroupName.Enter += new System.EventHandler(this.TxtSSubGroupName_Enter);
            this.TxtSSubGroupName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSSubGroupName_KeyDown);
            this.TxtSSubGroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSSubGroupName_KeyPress);
            this.TxtSSubGroupName.Leave += new System.EventHandler(this.TxtSDepartmentCode_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(295, 21);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // GrdAdd
            // 
            this.GrdAdd.Controls.Add(this.label7);
            this.GrdAdd.Controls.Add(this.label6);
            this.GrdAdd.Controls.Add(this.LblS2);
            this.GrdAdd.Controls.Add(this.txtSchCategoryNew);
            this.GrdAdd.Controls.Add(this.label5);
            this.GrdAdd.Controls.Add(this.txtMainGroupNew);
            this.GrdAdd.Controls.Add(this.label4);
            this.GrdAdd.Controls.Add(this.txtMainGroupExist);
            this.GrdAdd.Controls.Add(this.label3);
            this.GrdAdd.Controls.Add(this.txtSchCategoryExist);
            this.GrdAdd.Controls.Add(this.label1);
            this.GrdAdd.Controls.Add(this.label2);
            this.GrdAdd.Controls.Add(this.TxtAccountName);
            this.GrdAdd.Controls.Add(this.LblF1Help);
            this.GrdAdd.Controls.Add(this.LblS1);
            this.GrdAdd.Controls.Add(this.LblSubGroupNameNew);
            this.GrdAdd.Controls.Add(this.TxtSubGroupNameExist);
            this.GrdAdd.Controls.Add(this.TxtSubGroupNameNew);
            this.GrdAdd.Controls.Add(this.TxtAccountCode);
            this.GrdAdd.Controls.Add(this.BtnSubmit);
            this.GrdAdd.Controls.Add(this.LblMandatory);
            this.GrdAdd.Controls.Add(this.BtnCancel);
            this.GrdAdd.Controls.Add(this.LblDepartmentCode);
            this.GrdAdd.Controls.Add(this.LblSubGroupNameExist);
            this.GrdAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdAdd.Location = new System.Drawing.Point(7, -1);
            this.GrdAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdAdd.Name = "GrdAdd";
            this.GrdAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdAdd.Size = new System.Drawing.Size(976, 199);
            this.GrdAdd.TabIndex = 1;
            this.GrdAdd.TabStop = false;
            this.GrdAdd.Text = "Add";
            this.GrdAdd.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(482, 102);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(12, 15);
            this.label7.TabIndex = 24;
            this.label7.Text = "*";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(482, 74);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(12, 15);
            this.label6.TabIndex = 23;
            this.label6.Text = "*";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(482, 46);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 22;
            this.LblS2.Text = "*";
            // 
            // txtSchCategoryNew
            // 
            this.txtSchCategoryNew.BackColor = System.Drawing.SystemColors.Window;
            this.txtSchCategoryNew.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSchCategoryNew.Location = new System.Drawing.Point(651, 73);
            this.txtSchCategoryNew.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtSchCategoryNew.MaxLength = 100;
            this.txtSchCategoryNew.Name = "txtSchCategoryNew";
            this.txtSchCategoryNew.Size = new System.Drawing.Size(298, 21);
            this.txtSchCategoryNew.TabIndex = 20;
            this.txtSchCategoryNew.Tag = "";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(497, 73);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(152, 15);
            this.label5.TabIndex = 21;
            this.label5.Text = "Schedule Category (New) :";
            // 
            // txtMainGroupNew
            // 
            this.txtMainGroupNew.BackColor = System.Drawing.SystemColors.Window;
            this.txtMainGroupNew.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtMainGroupNew.Location = new System.Drawing.Point(651, 101);
            this.txtMainGroupNew.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtMainGroupNew.MaxLength = 100;
            this.txtMainGroupNew.Name = "txtMainGroupNew";
            this.txtMainGroupNew.Size = new System.Drawing.Size(298, 21);
            this.txtMainGroupNew.TabIndex = 18;
            this.txtMainGroupNew.Tag = "";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(532, 102);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(117, 15);
            this.label4.TabIndex = 19;
            this.label4.Text = "Main Group  (New) :";
            // 
            // txtMainGroupExist
            // 
            this.txtMainGroupExist.BackColor = System.Drawing.SystemColors.Window;
            this.txtMainGroupExist.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtMainGroupExist.Location = new System.Drawing.Point(181, 101);
            this.txtMainGroupExist.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtMainGroupExist.MaxLength = 100;
            this.txtMainGroupExist.Name = "txtMainGroupExist";
            this.txtMainGroupExist.Size = new System.Drawing.Size(298, 21);
            this.txtMainGroupExist.TabIndex = 16;
            this.txtMainGroupExist.Tag = "S Main Group Existing";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(44, 102);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(135, 15);
            this.label3.TabIndex = 17;
            this.label3.Text = "Main Group  (Existing) :";
            // 
            // txtSchCategoryExist
            // 
            this.txtSchCategoryExist.BackColor = System.Drawing.SystemColors.Window;
            this.txtSchCategoryExist.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSchCategoryExist.Location = new System.Drawing.Point(181, 73);
            this.txtSchCategoryExist.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtSchCategoryExist.MaxLength = 100;
            this.txtSchCategoryExist.Name = "txtSchCategoryExist";
            this.txtSchCategoryExist.Size = new System.Drawing.Size(298, 21);
            this.txtSchCategoryExist.TabIndex = 14;
            this.txtSchCategoryExist.Tag = "S Schedule Category Existing";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(9, 73);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(170, 15);
            this.label1.TabIndex = 15;
            this.label1.Text = "Schedule Category (Existing) :";
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.GrdSubGroup);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.LblSDepartmentCode);
            this.GrpEdit.Controls.Add(this.TxtSSubGroupName);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(7, 201);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(976, 326);
            this.GrpEdit.TabIndex = 2;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // GrdSubGroup
            // 
            this.GrdSubGroup.BackgroundColor = System.Drawing.Color.White;
            this.GrdSubGroup.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSubGroup.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdSubGroup.ColumnHeadersHeight = 40;
            this.GrdSubGroup.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSubGroup.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentName,
            this.DepartmentCode,
            this.GroupName,
            this.ScheduleCategory,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSubGroup.GridColor = System.Drawing.Color.Black;
            this.GrdSubGroup.Location = new System.Drawing.Point(24, 54);
            this.GrdSubGroup.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdSubGroup.Name = "GrdSubGroup";
            this.GrdSubGroup.RowHeadersWidth = 55;
            this.GrdSubGroup.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSubGroup.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSubGroup.Size = new System.Drawing.Size(894, 263);
            this.GrdSubGroup.TabIndex = 1;
            this.GrdSubGroup.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSubGroup_CellContentClick);
            this.GrdSubGroup.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSubGroup_RowsAdded);
            this.GrdSubGroup.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSubGroup_RowsRemoved);
            // 
            // DepartmentName
            // 
            this.DepartmentName.HeaderText = "Account Code";
            this.DepartmentName.Name = "DepartmentName";
            this.DepartmentName.ReadOnly = true;
            this.DepartmentName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // DepartmentCode
            // 
            this.DepartmentCode.HeaderText = "Account Name";
            this.DepartmentCode.Name = "DepartmentCode";
            this.DepartmentCode.ReadOnly = true;
            this.DepartmentCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentCode.Width = 220;
            // 
            // GroupName
            // 
            this.GroupName.HeaderText = "Group Name (Existing)";
            this.GroupName.Name = "GroupName";
            this.GroupName.Width = 160;
            // 
            // ScheduleCategory
            // 
            this.ScheduleCategory.HeaderText = "Schedule Category (Existing)";
            this.ScheduleCategory.Name = "ScheduleCategory";
            this.ScheduleCategory.Width = 160;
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
            // FrmChangeSubGroup
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(990, 532);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrdAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmChangeSubGroup";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Changing Sub Group";
            this.Activated += new System.EventHandler(this.FrmChangeSubGroup_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmDepartment_FormClosing);
            this.Load += new System.EventHandler(this.FrmChangeSubGroup_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmDepartment_KeyPress);
            this.GrdAdd.ResumeLayout(false);
            this.GrdAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSubGroup)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblDepartmentCode;
        private System.Windows.Forms.TextBox TxtAccountCode;
        private System.Windows.Forms.Label LblSubGroupNameExist;
        private System.Windows.Forms.TextBox TxtSubGroupNameExist;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSDepartmentCode;
        private System.Windows.Forms.TextBox TxtSSubGroupName;
        private System.Windows.Forms.Label LblHelp;
        private DataGridViewEx GrdSubGroup;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label LblSubGroupNameNew;
        private System.Windows.Forms.TextBox TxtSubGroupNameNew;
        private System.Windows.Forms.TextBox TxtAccountName;
        private System.Windows.Forms.Label LblF1Help;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.GroupBox GrdAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.TextBox txtMainGroupExist;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox txtSchCategoryExist;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox txtSchCategoryNew;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox txtMainGroupNew;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentName;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn GroupName;
        private System.Windows.Forms.DataGridViewTextBoxColumn ScheduleCategory;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}