namespace SWOT_MFG
{
    partial class UserRights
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(UserRights));
            this.label7 = new System.Windows.Forms.Label();
            this.CmbUser = new System.Windows.Forms.ComboBox();
            this.CmbDepartment = new System.Windows.Forms.ComboBox();
            this.TxtEmpName = new System.Windows.Forms.TextBox();
            this.TxtUserName = new System.Windows.Forms.TextBox();
            this.TxtCreate = new System.Windows.Forms.TextBox();
            this.TxtConfirm = new System.Windows.Forms.TextBox();
            this.TxtRoleDes = new System.Windows.Forms.TextBox();
            this.TxtEmpCode = new System.Windows.Forms.TextBox();
            this.TxtRoleNo = new System.Windows.Forms.TextBox();
            this.TxtDept = new System.Windows.Forms.TextBox();
            this.Inactive = new System.Windows.Forms.CheckBox();
            this.TblUserRights = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.PANSUPERUSER = new System.Windows.Forms.Panel();
            this.button2 = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.TXTOUT = new System.Windows.Forms.TextBox();
            this.TXTINP = new System.Windows.Forms.TextBox();
            this.CMDLimitActivation = new System.Windows.Forms.Button();
            this.TXTACTIVATIONCODE = new System.Windows.Forms.TextBox();
            this.label17 = new System.Windows.Forms.Label();
            this.label16 = new System.Windows.Forms.Label();
            this.label15 = new System.Windows.Forms.Label();
            this.label14 = new System.Windows.Forms.Label();
            this.label13 = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.lblMappedLocations = new System.Windows.Forms.Label();
            this.LblMand = new System.Windows.Forms.Label();
            this.ListBox2 = new System.Windows.Forms.ListBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.lblLocations = new System.Windows.Forms.Label();
            this.ListBox1 = new System.Windows.Forms.ListBox();
            this.l1 = new System.Windows.Forms.Label();
            this.l7 = new System.Windows.Forms.Label();
            this.l6 = new System.Windows.Forms.Label();
            this.l2 = new System.Windows.Forms.Label();
            this.l4 = new System.Windows.Forms.Label();
            this.l5 = new System.Windows.Forms.Label();
            this.l3 = new System.Windows.Forms.Label();
            this.ld = new System.Windows.Forms.Label();
            this.lr = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label11 = new System.Windows.Forms.Label();
            this.TxtEUserName = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.TxtEDepart = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.Cmbtype = new System.Windows.Forms.ComboBox();
            this.FlexUserRights = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.txtEDeptcode = new System.Windows.Forms.TextBox();
            this.TxtEEmployeeName = new System.Windows.Forms.TextBox();
            this.txtEEmpCode = new System.Windows.Forms.TextBox();
            this.TblUserRights.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.PANSUPERUSER.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexUserRights)).BeginInit();
            this.SuspendLayout();
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(188, 178);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(39, 15);
            this.label7.TabIndex = 8;
            this.label7.Text = "Role :";
            // 
            // CmbUser
            // 
            this.CmbUser.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbUser.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbUser.FormattingEnabled = true;
            this.CmbUser.Items.AddRange(new object[] {
            "SELECT",
            "User",
            "Admin",
            "Guest"});
            this.CmbUser.Location = new System.Drawing.Point(238, 16);
            this.CmbUser.Name = "CmbUser";
            this.CmbUser.Size = new System.Drawing.Size(170, 23);
            this.CmbUser.TabIndex = 1;
            this.CmbUser.Tag = "S User Type";
            this.CmbUser.SelectedIndexChanged += new System.EventHandler(this.CmbUser_SelectedIndexChanged);
            // 
            // CmbDepartment
            // 
            this.CmbDepartment.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbDepartment.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbDepartment.FormattingEnabled = true;
            this.CmbDepartment.Location = new System.Drawing.Point(238, 45);
            this.CmbDepartment.Name = "CmbDepartment";
            this.CmbDepartment.Size = new System.Drawing.Size(170, 23);
            this.CmbDepartment.TabIndex = 2;
            this.CmbDepartment.SelectedIndexChanged += new System.EventHandler(this.CmbDepartment_SelectedIndexChanged);
            // 
            // TxtEmpName
            // 
            this.TxtEmpName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmpName.Location = new System.Drawing.Point(238, 73);
            this.TxtEmpName.Name = "TxtEmpName";
            this.TxtEmpName.Size = new System.Drawing.Size(170, 21);
            this.TxtEmpName.TabIndex = 3;
            this.TxtEmpName.Tag = "S Employee Name";
            this.TxtEmpName.DoubleClick += new System.EventHandler(this.TxtEmpName_DoubleClick);
            this.TxtEmpName.Enter += new System.EventHandler(this.TxtEmpName_Enter);
            this.TxtEmpName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmpName_KeyDown);
            this.TxtEmpName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmpName_KeyPress);
            this.TxtEmpName.Leave += new System.EventHandler(this.TxtEmpName_Leave);
            // 
            // TxtUserName
            // 
            this.TxtUserName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtUserName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtUserName.Location = new System.Drawing.Point(238, 99);
            this.TxtUserName.Name = "TxtUserName";
            this.TxtUserName.Size = new System.Drawing.Size(170, 21);
            this.TxtUserName.TabIndex = 4;
            this.TxtUserName.Tag = "S User Name";
            this.TxtUserName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtUserName_KeyPress);
            this.TxtUserName.Leave += new System.EventHandler(this.TxtUserName_Leave);
            this.TxtUserName.Validating += new System.ComponentModel.CancelEventHandler(this.TxtUserName_Validating);
            // 
            // TxtCreate
            // 
            this.TxtCreate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCreate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCreate.Location = new System.Drawing.Point(238, 125);
            this.TxtCreate.MaxLength = 20;
            this.TxtCreate.Name = "TxtCreate";
            this.TxtCreate.Size = new System.Drawing.Size(170, 21);
            this.TxtCreate.TabIndex = 5;
            this.TxtCreate.Tag = "S Create Password";
            this.TxtCreate.UseSystemPasswordChar = true;
            this.TxtCreate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCreate_KeyPress);
            this.TxtCreate.Validated += new System.EventHandler(this.TxtCreate_Validated);
            // 
            // TxtConfirm
            // 
            this.TxtConfirm.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtConfirm.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtConfirm.Location = new System.Drawing.Point(238, 151);
            this.TxtConfirm.MaxLength = 20;
            this.TxtConfirm.Name = "TxtConfirm";
            this.TxtConfirm.Size = new System.Drawing.Size(170, 21);
            this.TxtConfirm.TabIndex = 6;
            this.TxtConfirm.Tag = "S Confirm Password";
            this.TxtConfirm.UseSystemPasswordChar = true;
            this.TxtConfirm.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtConfirm_KeyDown);
            this.TxtConfirm.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtConfirm_KeyPress);
            this.TxtConfirm.Validated += new System.EventHandler(this.TxtConfirm_Validated);
            // 
            // TxtRoleDes
            // 
            this.TxtRoleDes.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRoleDes.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRoleDes.Location = new System.Drawing.Point(238, 177);
            this.TxtRoleDes.Name = "TxtRoleDes";
            this.TxtRoleDes.Size = new System.Drawing.Size(170, 21);
            this.TxtRoleDes.TabIndex = 7;
            this.TxtRoleDes.Tag = "S Role";
            this.TxtRoleDes.DoubleClick += new System.EventHandler(this.TxtRoleDes_DoubleClick);
            this.TxtRoleDes.Enter += new System.EventHandler(this.TxtRoleDes_Enter);
            this.TxtRoleDes.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtRoleDes_KeyDown);
            this.TxtRoleDes.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtRoleDes_KeyPress);
            this.TxtRoleDes.Leave += new System.EventHandler(this.TxtRoleDes_Leave);
            // 
            // TxtEmpCode
            // 
            this.TxtEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpCode.Location = new System.Drawing.Point(271, 76);
            this.TxtEmpCode.Multiline = true;
            this.TxtEmpCode.Name = "TxtEmpCode";
            this.TxtEmpCode.Size = new System.Drawing.Size(108, 15);
            this.TxtEmpCode.TabIndex = 16;
            this.TxtEmpCode.TabStop = false;
            this.TxtEmpCode.Visible = false;
            // 
            // TxtRoleNo
            // 
            this.TxtRoleNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRoleNo.Location = new System.Drawing.Point(271, 177);
            this.TxtRoleNo.Name = "TxtRoleNo";
            this.TxtRoleNo.Size = new System.Drawing.Size(108, 21);
            this.TxtRoleNo.TabIndex = 17;
            this.TxtRoleNo.TabStop = false;
            this.TxtRoleNo.Visible = false;
            // 
            // TxtDept
            // 
            this.TxtDept.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDept.Location = new System.Drawing.Point(258, 48);
            this.TxtDept.Name = "TxtDept";
            this.TxtDept.Size = new System.Drawing.Size(108, 21);
            this.TxtDept.TabIndex = 18;
            this.TxtDept.TabStop = false;
            this.TxtDept.Visible = false;
            // 
            // Inactive
            // 
            this.Inactive.AutoSize = true;
            this.Inactive.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Inactive.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Inactive.Location = new System.Drawing.Point(426, 18);
            this.Inactive.Name = "Inactive";
            this.Inactive.Size = new System.Drawing.Size(67, 19);
            this.Inactive.TabIndex = 8;
            this.Inactive.Text = "Inactive";
            this.Inactive.UseVisualStyleBackColor = false;
            // 
            // TblUserRights
            // 
            this.TblUserRights.Controls.Add(this.Add);
            this.TblUserRights.Controls.Add(this.Edit);
            this.TblUserRights.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TblUserRights.Location = new System.Drawing.Point(12, 3);
            this.TblUserRights.Name = "TblUserRights";
            this.TblUserRights.SelectedIndex = 0;
            this.TblUserRights.Size = new System.Drawing.Size(657, 480);
            this.TblUserRights.TabIndex = 20;
            this.TblUserRights.SelectedIndexChanged += new System.EventHandler(this.TblUserRights_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(649, 452);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.PANSUPERUSER);
            this.groupBox1.Controls.Add(this.label17);
            this.groupBox1.Controls.Add(this.label16);
            this.groupBox1.Controls.Add(this.label15);
            this.groupBox1.Controls.Add(this.label14);
            this.groupBox1.Controls.Add(this.label13);
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.lblMappedLocations);
            this.groupBox1.Controls.Add(this.LblMand);
            this.groupBox1.Controls.Add(this.ListBox2);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.BtnPrevious);
            this.groupBox1.Controls.Add(this.BtnLast);
            this.groupBox1.Controls.Add(this.BtnNext);
            this.groupBox1.Controls.Add(this.BtnFirst);
            this.groupBox1.Controls.Add(this.CmbDepartment);
            this.groupBox1.Controls.Add(this.TxtDept);
            this.groupBox1.Controls.Add(this.lblLocations);
            this.groupBox1.Controls.Add(this.label7);
            this.groupBox1.Controls.Add(this.TxtEmpName);
            this.groupBox1.Controls.Add(this.ListBox1);
            this.groupBox1.Controls.Add(this.TxtUserName);
            this.groupBox1.Controls.Add(this.TxtCreate);
            this.groupBox1.Controls.Add(this.l1);
            this.groupBox1.Controls.Add(this.TxtConfirm);
            this.groupBox1.Controls.Add(this.l7);
            this.groupBox1.Controls.Add(this.l6);
            this.groupBox1.Controls.Add(this.TxtRoleDes);
            this.groupBox1.Controls.Add(this.l2);
            this.groupBox1.Controls.Add(this.l4);
            this.groupBox1.Controls.Add(this.l5);
            this.groupBox1.Controls.Add(this.l3);
            this.groupBox1.Controls.Add(this.Inactive);
            this.groupBox1.Controls.Add(this.ld);
            this.groupBox1.Controls.Add(this.CmbUser);
            this.groupBox1.Controls.Add(this.lr);
            this.groupBox1.Controls.Add(this.TxtEmpCode);
            this.groupBox1.Controls.Add(this.TxtRoleNo);
            this.groupBox1.Location = new System.Drawing.Point(4, -1);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(637, 448);
            this.groupBox1.TabIndex = 56;
            this.groupBox1.TabStop = false;
            // 
            // PANSUPERUSER
            // 
            this.PANSUPERUSER.Controls.Add(this.button2);
            this.PANSUPERUSER.Controls.Add(this.button1);
            this.PANSUPERUSER.Controls.Add(this.TXTOUT);
            this.PANSUPERUSER.Controls.Add(this.TXTINP);
            this.PANSUPERUSER.Controls.Add(this.CMDLimitActivation);
            this.PANSUPERUSER.Controls.Add(this.TXTACTIVATIONCODE);
            this.PANSUPERUSER.Location = new System.Drawing.Point(469, 49);
            this.PANSUPERUSER.Name = "PANSUPERUSER";
            this.PANSUPERUSER.Size = new System.Drawing.Size(168, 163);
            this.PANSUPERUSER.TabIndex = 68;
            this.PANSUPERUSER.Visible = false;
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.White;
            this.button2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button2.BackgroundImage")));
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.White;
            this.button2.Location = new System.Drawing.Point(83, 97);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(82, 30);
            this.button2.TabIndex = 21;
            this.button2.Text = "Decrypt";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(0, 98);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(82, 30);
            this.button1.TabIndex = 20;
            this.button1.Text = "Encrypt";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // TXTOUT
            // 
            this.TXTOUT.Location = new System.Drawing.Point(3, 133);
            this.TXTOUT.MaxLength = 150;
            this.TXTOUT.Name = "TXTOUT";
            this.TXTOUT.Size = new System.Drawing.Size(159, 21);
            this.TXTOUT.TabIndex = 19;
            // 
            // TXTINP
            // 
            this.TXTINP.Location = new System.Drawing.Point(3, 69);
            this.TXTINP.MaxLength = 150;
            this.TXTINP.Name = "TXTINP";
            this.TXTINP.Size = new System.Drawing.Size(159, 21);
            this.TXTINP.TabIndex = 18;
            // 
            // CMDLimitActivation
            // 
            this.CMDLimitActivation.BackColor = System.Drawing.Color.White;
            this.CMDLimitActivation.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("CMDLimitActivation.BackgroundImage")));
            this.CMDLimitActivation.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.CMDLimitActivation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CMDLimitActivation.ForeColor = System.Drawing.Color.White;
            this.CMDLimitActivation.Location = new System.Drawing.Point(83, 30);
            this.CMDLimitActivation.Name = "CMDLimitActivation";
            this.CMDLimitActivation.Size = new System.Drawing.Size(82, 30);
            this.CMDLimitActivation.TabIndex = 17;
            this.CMDLimitActivation.Text = "&Activation";
            this.CMDLimitActivation.UseVisualStyleBackColor = false;
            this.CMDLimitActivation.Click += new System.EventHandler(this.CMDLimitActivation_Click);
            // 
            // TXTACTIVATIONCODE
            // 
            this.TXTACTIVATIONCODE.Location = new System.Drawing.Point(3, 3);
            this.TXTACTIVATIONCODE.MaxLength = 150;
            this.TXTACTIVATIONCODE.Name = "TXTACTIVATIONCODE";
            this.TXTACTIVATIONCODE.Size = new System.Drawing.Size(159, 21);
            this.TXTACTIVATIONCODE.TabIndex = 0;
            // 
            // label17
            // 
            this.label17.AutoSize = true;
            this.label17.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label17.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label17.Location = new System.Drawing.Point(125, 153);
            this.label17.Name = "label17";
            this.label17.Size = new System.Drawing.Size(113, 15);
            this.label17.TabIndex = 67;
            this.label17.Text = "Confirm Password :";
            // 
            // label16
            // 
            this.label16.AutoSize = true;
            this.label16.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label16.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label16.Location = new System.Drawing.Point(132, 126);
            this.label16.Name = "label16";
            this.label16.Size = new System.Drawing.Size(106, 15);
            this.label16.TabIndex = 66;
            this.label16.Text = "Create Password :";
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label15.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.Location = new System.Drawing.Point(156, 100);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(76, 15);
            this.label15.TabIndex = 65;
            this.label15.Text = "User Name :";
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label14.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.Location = new System.Drawing.Point(131, 75);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(105, 15);
            this.label14.TabIndex = 64;
            this.label14.Text = "Employee Name :";
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.Location = new System.Drawing.Point(155, 48);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(78, 15);
            this.label13.TabIndex = 63;
            this.label13.Text = "Department :";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.Location = new System.Drawing.Point(164, 20);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(68, 15);
            this.label12.TabIndex = 62;
            this.label12.Text = "User Type :";
            // 
            // lblMappedLocations
            // 
            this.lblMappedLocations.AutoSize = true;
            this.lblMappedLocations.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lblMappedLocations.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblMappedLocations.Location = new System.Drawing.Point(363, 215);
            this.lblMappedLocations.Name = "lblMappedLocations";
            this.lblMappedLocations.Size = new System.Drawing.Size(109, 15);
            this.lblMappedLocations.TabIndex = 61;
            this.lblMappedLocations.Text = "Mapped Locations";
            // 
            // LblMand
            // 
            this.LblMand.AutoSize = true;
            this.LblMand.ForeColor = System.Drawing.Color.Blue;
            this.LblMand.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.LblMand.Location = new System.Drawing.Point(517, 423);
            this.LblMand.Name = "LblMand";
            this.LblMand.Size = new System.Drawing.Size(109, 15);
            this.LblMand.TabIndex = 34;
            this.LblMand.Text = "* Mandatory Fields";
            // 
            // ListBox2
            // 
            this.ListBox2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ListBox2.FormattingEnabled = true;
            this.ListBox2.ItemHeight = 15;
            this.ListBox2.Location = new System.Drawing.Point(360, 235);
            this.ListBox2.Name = "ListBox2";
            this.ListBox2.Size = new System.Drawing.Size(220, 139);
            this.ListBox2.TabIndex = 60;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(246, 405);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 15;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(338, 405);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 16;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.Location = new System.Drawing.Point(316, 260);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(25, 21);
            this.BtnPrevious.TabIndex = 56;
            this.BtnPrevious.Text = "<<";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // BtnLast
            // 
            this.BtnLast.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLast.Location = new System.Drawing.Point(315, 342);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(25, 21);
            this.BtnLast.TabIndex = 59;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnNext
            // 
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.Location = new System.Drawing.Point(315, 288);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(25, 20);
            this.BtnNext.TabIndex = 57;
            this.BtnNext.Text = ">";
            this.BtnNext.UseVisualStyleBackColor = true;
            this.BtnNext.Click += new System.EventHandler(this.BtnNext_Click);
            // 
            // BtnFirst
            // 
            this.BtnFirst.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnFirst.Location = new System.Drawing.Point(315, 315);
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.Size = new System.Drawing.Size(25, 20);
            this.BtnFirst.TabIndex = 58;
            this.BtnFirst.Text = "<";
            this.BtnFirst.UseVisualStyleBackColor = true;
            this.BtnFirst.Click += new System.EventHandler(this.BtnFirst_Click);
            // 
            // lblLocations
            // 
            this.lblLocations.AutoSize = true;
            this.lblLocations.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lblLocations.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblLocations.Location = new System.Drawing.Point(82, 215);
            this.lblLocations.Name = "lblLocations";
            this.lblLocations.Size = new System.Drawing.Size(60, 15);
            this.lblLocations.TabIndex = 54;
            this.lblLocations.Text = "Locations";
            // 
            // ListBox1
            // 
            this.ListBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ListBox1.FormattingEnabled = true;
            this.ListBox1.ItemHeight = 15;
            this.ListBox1.Location = new System.Drawing.Point(76, 235);
            this.ListBox1.Name = "ListBox1";
            this.ListBox1.Size = new System.Drawing.Size(220, 139);
            this.ListBox1.TabIndex = 9;
            this.ListBox1.Validated += new System.EventHandler(this.ListBox1_Validated);
            // 
            // l1
            // 
            this.l1.AutoSize = true;
            this.l1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.l1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.l1.ForeColor = System.Drawing.Color.Blue;
            this.l1.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.l1.Location = new System.Drawing.Point(223, 21);
            this.l1.Name = "l1";
            this.l1.Size = new System.Drawing.Size(12, 15);
            this.l1.TabIndex = 41;
            this.l1.Text = "*";
            // 
            // l7
            // 
            this.l7.AutoSize = true;
            this.l7.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.l7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.l7.ForeColor = System.Drawing.Color.Blue;
            this.l7.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.l7.Location = new System.Drawing.Point(223, 180);
            this.l7.Name = "l7";
            this.l7.Size = new System.Drawing.Size(12, 15);
            this.l7.TabIndex = 40;
            this.l7.Text = "*";
            // 
            // l6
            // 
            this.l6.AutoSize = true;
            this.l6.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.l6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.l6.ForeColor = System.Drawing.Color.Blue;
            this.l6.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.l6.Location = new System.Drawing.Point(223, 154);
            this.l6.Name = "l6";
            this.l6.Size = new System.Drawing.Size(12, 15);
            this.l6.TabIndex = 39;
            this.l6.Text = "*";
            // 
            // l2
            // 
            this.l2.AutoSize = true;
            this.l2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.l2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.l2.ForeColor = System.Drawing.Color.Blue;
            this.l2.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.l2.Location = new System.Drawing.Point(223, 49);
            this.l2.Name = "l2";
            this.l2.Size = new System.Drawing.Size(12, 15);
            this.l2.TabIndex = 38;
            this.l2.Text = "*";
            // 
            // l4
            // 
            this.l4.AutoSize = true;
            this.l4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.l4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.l4.ForeColor = System.Drawing.Color.Blue;
            this.l4.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.l4.Location = new System.Drawing.Point(223, 103);
            this.l4.Name = "l4";
            this.l4.Size = new System.Drawing.Size(12, 15);
            this.l4.TabIndex = 37;
            this.l4.Text = "*";
            // 
            // l5
            // 
            this.l5.AutoSize = true;
            this.l5.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.l5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.l5.ForeColor = System.Drawing.Color.Blue;
            this.l5.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.l5.Location = new System.Drawing.Point(223, 128);
            this.l5.Name = "l5";
            this.l5.Size = new System.Drawing.Size(12, 15);
            this.l5.TabIndex = 36;
            this.l5.Text = "*";
            // 
            // l3
            // 
            this.l3.AutoSize = true;
            this.l3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.l3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.l3.ForeColor = System.Drawing.Color.Blue;
            this.l3.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.l3.Location = new System.Drawing.Point(223, 76);
            this.l3.Name = "l3";
            this.l3.Size = new System.Drawing.Size(12, 15);
            this.l3.TabIndex = 35;
            this.l3.Text = "*";
            // 
            // ld
            // 
            this.ld.AutoSize = true;
            this.ld.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ld.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ld.ForeColor = System.Drawing.Color.Blue;
            this.ld.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.ld.Location = new System.Drawing.Point(411, 76);
            this.ld.Name = "ld";
            this.ld.Size = new System.Drawing.Size(55, 15);
            this.ld.TabIndex = 33;
            this.ld.Text = "Press F1";
            // 
            // lr
            // 
            this.lr.AutoSize = true;
            this.lr.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lr.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lr.ForeColor = System.Drawing.Color.Blue;
            this.lr.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lr.Location = new System.Drawing.Point(411, 180);
            this.lr.Name = "lr";
            this.lr.Size = new System.Drawing.Size(55, 15);
            this.lr.TabIndex = 32;
            this.lr.Text = "Press F1";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.BtnProcess);
            this.Edit.Controls.Add(this.label11);
            this.Edit.Controls.Add(this.TxtEUserName);
            this.Edit.Controls.Add(this.label10);
            this.Edit.Controls.Add(this.TxtEDepart);
            this.Edit.Controls.Add(this.label9);
            this.Edit.Controls.Add(this.label8);
            this.Edit.Controls.Add(this.Cmbtype);
            this.Edit.Controls.Add(this.FlexUserRights);
            this.Edit.Controls.Add(this.txtEDeptcode);
            this.Edit.Controls.Add(this.TxtEEmployeeName);
            this.Edit.Controls.Add(this.txtEEmpCode);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(649, 452);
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
            this.BtnShowAll.Location = new System.Drawing.Point(340, 64);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 6;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(340, 24);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 5;
            this.BtnProcess.Text = "&Get";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.Location = new System.Drawing.Point(32, 34);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(73, 15);
            this.label11.TabIndex = 8;
            this.label11.Text = "UserName :";
            // 
            // TxtEUserName
            // 
            this.TxtEUserName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEUserName.Location = new System.Drawing.Point(112, 34);
            this.TxtEUserName.Name = "TxtEUserName";
            this.TxtEUserName.Size = new System.Drawing.Size(180, 21);
            this.TxtEUserName.TabIndex = 2;
            this.TxtEUserName.DoubleClick += new System.EventHandler(this.TxtEUserName_DoubleClick);
            this.TxtEUserName.Enter += new System.EventHandler(this.TxtEUserName_Enter);
            this.TxtEUserName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEUserName_KeyDown);
            this.TxtEUserName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEUserName_KeyPress);
            this.TxtEUserName.Leave += new System.EventHandler(this.TxtEUserName_Leave);
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(27, 86);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(78, 15);
            this.label10.TabIndex = 6;
            this.label10.Text = "Department :";
            // 
            // TxtEDepart
            // 
            this.TxtEDepart.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEDepart.Location = new System.Drawing.Point(112, 86);
            this.TxtEDepart.Name = "TxtEDepart";
            this.TxtEDepart.Size = new System.Drawing.Size(180, 21);
            this.TxtEDepart.TabIndex = 4;
            this.TxtEDepart.DoubleClick += new System.EventHandler(this.TxtEDepart_DoubleClick);
            this.TxtEDepart.Enter += new System.EventHandler(this.TxtEDepart_Enter);
            this.TxtEDepart.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEDepart_KeyDown);
            this.TxtEDepart.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEDepart_KeyPress);
            this.TxtEDepart.Leave += new System.EventHandler(this.TxtEDepart_Leave);
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(37, 60);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(68, 15);
            this.label9.TabIndex = 4;
            this.label9.Text = "Employee :";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(37, 10);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(68, 15);
            this.label8.TabIndex = 3;
            this.label8.Text = "User Type :";
            // 
            // Cmbtype
            // 
            this.Cmbtype.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.Cmbtype.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Cmbtype.FormattingEnabled = true;
            this.Cmbtype.Items.AddRange(new object[] {
            "SELECT",
            "User",
            "Admin",
            "Guest"});
            this.Cmbtype.Location = new System.Drawing.Point(112, 7);
            this.Cmbtype.Name = "Cmbtype";
            this.Cmbtype.Size = new System.Drawing.Size(180, 23);
            this.Cmbtype.TabIndex = 1;
            this.Cmbtype.SelectedIndexChanged += new System.EventHandler(this.Cmbtype_SelectedIndexChanged);
            // 
            // FlexUserRights
            // 
            this.FlexUserRights.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlexUserRights.AllowEditing = false;
            this.FlexUserRights.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlexUserRights.ColumnInfo = resources.GetString("FlexUserRights.ColumnInfo");
            this.FlexUserRights.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexUserRights.Location = new System.Drawing.Point(21, 123);
            this.FlexUserRights.Name = "FlexUserRights";
            this.FlexUserRights.Rows.Count = 2;
            this.FlexUserRights.Rows.DefaultSize = 20;
            this.FlexUserRights.Size = new System.Drawing.Size(606, 314);
            this.FlexUserRights.StyleInfo = resources.GetString("FlexUserRights.StyleInfo");
            this.FlexUserRights.TabIndex = 0;
            this.FlexUserRights.TabStop = false;
            this.FlexUserRights.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlexUserRights_MouseClick);
            // 
            // txtEDeptcode
            // 
            this.txtEDeptcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtEDeptcode.Location = new System.Drawing.Point(170, 86);
            this.txtEDeptcode.Name = "txtEDeptcode";
            this.txtEDeptcode.Size = new System.Drawing.Size(69, 21);
            this.txtEDeptcode.TabIndex = 10;
            this.txtEDeptcode.TabStop = false;
            this.txtEDeptcode.Visible = false;
            // 
            // TxtEEmployeeName
            // 
            this.TxtEEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEEmployeeName.Location = new System.Drawing.Point(112, 60);
            this.TxtEEmployeeName.Name = "TxtEEmployeeName";
            this.TxtEEmployeeName.Size = new System.Drawing.Size(180, 21);
            this.TxtEEmployeeName.TabIndex = 3;
            this.TxtEEmployeeName.DoubleClick += new System.EventHandler(this.TxtEEmployeeName_DoubleClick);
            this.TxtEEmployeeName.Enter += new System.EventHandler(this.TxtEEmployeeName_Enter);
            this.TxtEEmployeeName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEEmployeeName_KeyDown);
            this.TxtEEmployeeName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEEmployeeName_KeyPress);
            this.TxtEEmployeeName.Leave += new System.EventHandler(this.TxtEEmployeeName_Leave);
            // 
            // txtEEmpCode
            // 
            this.txtEEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtEEmpCode.Location = new System.Drawing.Point(154, 60);
            this.txtEEmpCode.Name = "txtEEmpCode";
            this.txtEEmpCode.Size = new System.Drawing.Size(69, 21);
            this.txtEEmpCode.TabIndex = 9;
            this.txtEEmpCode.TabStop = false;
            this.txtEEmpCode.Visible = false;
            // 
            // UserRights
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(681, 487);
            this.Controls.Add(this.TblUserRights);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "UserRights";
            this.Tag = "User Creation";
            this.Text = "User Creation";
            this.Activated += new System.EventHandler(this.UserRights_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.UserRights_FormClosing);
            this.Load += new System.EventHandler(this.UserRights_Load);
            this.TblUserRights.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.PANSUPERUSER.ResumeLayout(false);
            this.PANSUPERUSER.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexUserRights)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.ComboBox CmbUser;
        private System.Windows.Forms.ComboBox CmbDepartment;
        private System.Windows.Forms.TextBox TxtEmpName;
        private System.Windows.Forms.TextBox TxtUserName;
        private System.Windows.Forms.TextBox TxtCreate;
        private System.Windows.Forms.TextBox TxtConfirm;
        private System.Windows.Forms.TextBox TxtRoleDes;
        private System.Windows.Forms.TextBox TxtEmpCode;
        private System.Windows.Forms.TextBox TxtRoleNo;
        private System.Windows.Forms.TextBox TxtDept;
        private System.Windows.Forms.CheckBox Inactive;
        private System.Windows.Forms.TabControl TblUserRights;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexUserRights;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox TxtEEmployeeName;
        private System.Windows.Forms.ComboBox Cmbtype;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.TextBox TxtEUserName;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.TextBox TxtEDepart;
        private System.Windows.Forms.TextBox txtEDeptcode;
        private System.Windows.Forms.TextBox txtEEmpCode;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label ld;
        private System.Windows.Forms.Label lr;
        private System.Windows.Forms.Label LblMand;
        private System.Windows.Forms.Label l1;
        private System.Windows.Forms.Label l7;
        private System.Windows.Forms.Label l6;
        private System.Windows.Forms.Label l2;
        private System.Windows.Forms.Label l4;
        private System.Windows.Forms.Label l5;
        private System.Windows.Forms.Label l3;
        private System.Windows.Forms.ListBox ListBox1;
        private System.Windows.Forms.Label lblLocations;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label lblMappedLocations;
        private System.Windows.Forms.ListBox ListBox2;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Label label16;
        private System.Windows.Forms.Label label15;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Label label17;
        private System.Windows.Forms.Panel PANSUPERUSER;
        private System.Windows.Forms.Button CMDLimitActivation;
        private System.Windows.Forms.TextBox TXTACTIVATIONCODE;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.TextBox TXTOUT;
        private System.Windows.Forms.TextBox TXTINP;
    }
}