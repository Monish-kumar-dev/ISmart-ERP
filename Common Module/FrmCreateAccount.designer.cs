namespace SWOT_MFG
{
    partial class FrmCreateAccount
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCreateAccount));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.TreeNode treeNode1 = new System.Windows.Forms.TreeNode("Payroll");
            System.Windows.Forms.TreeNode treeNode2 = new System.Windows.Forms.TreeNode("Accounts");
            System.Windows.Forms.TreeNode treeNode3 = new System.Windows.Forms.TreeNode("Personal Profile");
            System.Windows.Forms.TreeNode treeNode4 = new System.Windows.Forms.TreeNode("Purchase");
            System.Windows.Forms.TreeNode treeNode5 = new System.Windows.Forms.TreeNode("Sales");
            System.Windows.Forms.TreeNode treeNode6 = new System.Windows.Forms.TreeNode("Stores");
            System.Windows.Forms.TreeNode treeNode7 = new System.Windows.Forms.TreeNode("Production");
            System.Windows.Forms.TreeNode treeNode8 = new System.Windows.Forms.TreeNode("Quality");
            System.Windows.Forms.TreeNode treeNode9 = new System.Windows.Forms.TreeNode("User Rights", new System.Windows.Forms.TreeNode[] {
            treeNode1,
            treeNode2,
            treeNode3,
            treeNode4,
            treeNode5,
            treeNode6,
            treeNode7,
            treeNode8});
            this.TbCtrlCreateAccount = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnAuthentication = new System.Windows.Forms.Button();
            this.ChkInActive = new System.Windows.Forms.CheckBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblConfirmNewPassword = new System.Windows.Forms.Label();
            this.TxtConfirmNewPassword = new System.Windows.Forms.TextBox();
            this.LblS6 = new System.Windows.Forms.Label();
            this.LblS5 = new System.Windows.Forms.Label();
            this.LblS4 = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblConfirmPassword = new System.Windows.Forms.Label();
            this.LblPassword = new System.Windows.Forms.Label();
            this.LblUserName = new System.Windows.Forms.Label();
            this.TxtUserName = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblEmployeeName = new System.Windows.Forms.Label();
            this.LblDepartmentName = new System.Windows.Forms.Label();
            this.CmbUserType = new System.Windows.Forms.ComboBox();
            this.LblUserType = new System.Windows.Forms.Label();
            this.LblOldPassword = new System.Windows.Forms.Label();
            this.LblNewPassword = new System.Windows.Forms.Label();
            this.TxtPassword = new System.Windows.Forms.TextBox();
            this.TxtOldPassword = new System.Windows.Forms.TextBox();
            this.TxtConfirmPassword = new System.Windows.Forms.TextBox();
            this.TxtNewPassword = new System.Windows.Forms.TextBox();
            this.CmbDepartment = new System.Windows.Forms.ComboBox();
            this.TxtDepartmentCode = new System.Windows.Forms.TextBox();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblSHelp = new System.Windows.Forms.Label();
            this.LblSEmployeeName = new System.Windows.Forms.Label();
            this.CmbSUserType = new System.Windows.Forms.ComboBox();
            this.LblSUserType = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdCreateAccount = new SWOT_MFG.DataGridViewEx();
            this.UserType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Department = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EmployeeName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.UserName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TxtSEmployeeName = new System.Windows.Forms.TextBox();
            this.TxtSEmployeeCode = new System.Windows.Forms.TextBox();
            this.MainTree = new System.Windows.Forms.TreeView();
            this.SubTree = new System.Windows.Forms.TreeView();
            this.ChkUpdate = new System.Windows.Forms.CheckBox();
            this.ChkDelete = new System.Windows.Forms.CheckBox();
            this.BtnCancel2 = new System.Windows.Forms.Button();
            this.BtnOk = new System.Windows.Forms.Button();
            this.TbCtrlCreateAccount.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCreateAccount)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlCreateAccount
            // 
            this.TbCtrlCreateAccount.Controls.Add(this.Add);
            this.TbCtrlCreateAccount.Controls.Add(this.Edit);
            this.TbCtrlCreateAccount.Location = new System.Drawing.Point(1, 1);
            this.TbCtrlCreateAccount.Name = "TbCtrlCreateAccount";
            this.TbCtrlCreateAccount.SelectedIndex = 0;
            this.TbCtrlCreateAccount.Size = new System.Drawing.Size(608, 442);
            this.TbCtrlCreateAccount.TabIndex = 0;
            this.TbCtrlCreateAccount.SelectedIndexChanged += new System.EventHandler(this.TbCtrlCreateAccount_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnAuthentication);
            this.Add.Controls.Add(this.ChkInActive);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblConfirmNewPassword);
            this.Add.Controls.Add(this.TxtConfirmNewPassword);
            this.Add.Controls.Add(this.LblS6);
            this.Add.Controls.Add(this.LblS5);
            this.Add.Controls.Add(this.LblS4);
            this.Add.Controls.Add(this.LblS3);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.LblConfirmPassword);
            this.Add.Controls.Add(this.LblPassword);
            this.Add.Controls.Add(this.LblUserName);
            this.Add.Controls.Add(this.TxtUserName);
            this.Add.Controls.Add(this.LblHelp);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.LblEmployeeName);
            this.Add.Controls.Add(this.LblDepartmentName);
            this.Add.Controls.Add(this.CmbUserType);
            this.Add.Controls.Add(this.LblUserType);
            this.Add.Controls.Add(this.LblOldPassword);
            this.Add.Controls.Add(this.LblNewPassword);
            this.Add.Controls.Add(this.TxtPassword);
            this.Add.Controls.Add(this.TxtOldPassword);
            this.Add.Controls.Add(this.TxtConfirmPassword);
            this.Add.Controls.Add(this.TxtNewPassword);
            this.Add.Controls.Add(this.CmbDepartment);
            this.Add.Controls.Add(this.TxtDepartmentCode);
            this.Add.Controls.Add(this.TxtEmployeeName);
            this.Add.Controls.Add(this.TxtEmployeeCode);
            this.Add.Location = new System.Drawing.Point(4, 27);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(600, 411);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(432, 363);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(126, 18);
            this.LblMandatory.TabIndex = 9;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnAuthentication
            // 
            this.BtnAuthentication.BackColor = System.Drawing.Color.White;
            this.BtnAuthentication.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnAuthentication.BackgroundImage")));
            this.BtnAuthentication.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnAuthentication.ForeColor = System.Drawing.Color.White;
            this.BtnAuthentication.Location = new System.Drawing.Point(225, 294);
            this.BtnAuthentication.Name = "BtnAuthentication";
            this.BtnAuthentication.Size = new System.Drawing.Size(150, 34);
            this.BtnAuthentication.TabIndex = 6;
            this.BtnAuthentication.Text = "&Authentication";
            this.BtnAuthentication.UseVisualStyleBackColor = false;
            this.BtnAuthentication.Click += new System.EventHandler(this.BtnAuthentication_Click);
            // 
            // ChkInActive
            // 
            this.ChkInActive.AutoSize = true;
            this.ChkInActive.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkInActive.Location = new System.Drawing.Point(364, 28);
            this.ChkInActive.Name = "ChkInActive";
            this.ChkInActive.Size = new System.Drawing.Size(77, 22);
            this.ChkInActive.TabIndex = 89;
            this.ChkInActive.Text = "InActive";
            this.ChkInActive.UseVisualStyleBackColor = true;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(300, 356);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 8;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(199, 356);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 7;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblConfirmNewPassword
            // 
            this.LblConfirmNewPassword.AutoSize = true;
            this.LblConfirmNewPassword.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblConfirmNewPassword.Location = new System.Drawing.Point(43, 246);
            this.LblConfirmNewPassword.Name = "LblConfirmNewPassword";
            this.LblConfirmNewPassword.Size = new System.Drawing.Size(158, 18);
            this.LblConfirmNewPassword.TabIndex = 84;
            this.LblConfirmNewPassword.Text = "Confirm New Password :";
            this.LblConfirmNewPassword.Visible = false;
            // 
            // TxtConfirmNewPassword
            // 
            this.TxtConfirmNewPassword.BackColor = System.Drawing.SystemColors.Window;
            this.TxtConfirmNewPassword.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtConfirmNewPassword.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtConfirmNewPassword.Location = new System.Drawing.Point(209, 243);
            this.TxtConfirmNewPassword.MaxLength = 100;
            this.TxtConfirmNewPassword.Name = "TxtConfirmNewPassword";
            this.TxtConfirmNewPassword.PasswordChar = '*';
            this.TxtConfirmNewPassword.Size = new System.Drawing.Size(200, 26);
            this.TxtConfirmNewPassword.TabIndex = 6;
            this.TxtConfirmNewPassword.Tag = "";
            this.TxtConfirmNewPassword.Visible = false;
            this.TxtConfirmNewPassword.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtConfirmNewPassword_KeyPress);
            this.TxtConfirmNewPassword.Validated += new System.EventHandler(this.TxtConfirmNewPassword_Validated);
            // 
            // LblS6
            // 
            this.LblS6.AutoSize = true;
            this.LblS6.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS6.ForeColor = System.Drawing.Color.Blue;
            this.LblS6.Location = new System.Drawing.Point(416, 210);
            this.LblS6.Name = "LblS6";
            this.LblS6.Size = new System.Drawing.Size(15, 18);
            this.LblS6.TabIndex = 78;
            this.LblS6.Text = "*";
            // 
            // LblS5
            // 
            this.LblS5.AutoSize = true;
            this.LblS5.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS5.ForeColor = System.Drawing.Color.Blue;
            this.LblS5.Location = new System.Drawing.Point(416, 173);
            this.LblS5.Name = "LblS5";
            this.LblS5.Size = new System.Drawing.Size(15, 18);
            this.LblS5.TabIndex = 77;
            this.LblS5.Text = "*";
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(416, 137);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(15, 18);
            this.LblS4.TabIndex = 76;
            this.LblS4.Text = "*";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(416, 104);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 75;
            this.LblS3.Text = "*";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(341, 29);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 74;
            this.LblS1.Text = "*";
            // 
            // LblConfirmPassword
            // 
            this.LblConfirmPassword.AutoSize = true;
            this.LblConfirmPassword.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblConfirmPassword.Location = new System.Drawing.Point(75, 210);
            this.LblConfirmPassword.Name = "LblConfirmPassword";
            this.LblConfirmPassword.Size = new System.Drawing.Size(126, 18);
            this.LblConfirmPassword.TabIndex = 73;
            this.LblConfirmPassword.Text = "Confirm Password :";
            // 
            // LblPassword
            // 
            this.LblPassword.AutoSize = true;
            this.LblPassword.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPassword.Location = new System.Drawing.Point(129, 174);
            this.LblPassword.Name = "LblPassword";
            this.LblPassword.Size = new System.Drawing.Size(74, 18);
            this.LblPassword.TabIndex = 71;
            this.LblPassword.Text = "Password :";
            // 
            // LblUserName
            // 
            this.LblUserName.AutoSize = true;
            this.LblUserName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblUserName.Location = new System.Drawing.Point(121, 138);
            this.LblUserName.Name = "LblUserName";
            this.LblUserName.Size = new System.Drawing.Size(83, 18);
            this.LblUserName.TabIndex = 69;
            this.LblUserName.Text = "User Name :";
            // 
            // TxtUserName
            // 
            this.TxtUserName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtUserName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtUserName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtUserName.Location = new System.Drawing.Point(209, 135);
            this.TxtUserName.MaxLength = 100;
            this.TxtUserName.Name = "TxtUserName";
            this.TxtUserName.Size = new System.Drawing.Size(200, 26);
            this.TxtUserName.TabIndex = 3;
            this.TxtUserName.Tag = "S User Name";
            this.TxtUserName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtUserName_KeyDown);
            this.TxtUserName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtUserName_KeyPress);
            this.TxtUserName.Validated += new System.EventHandler(this.TxtUserName_Validated);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(439, 66);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(113, 18);
            this.LblHelp.TabIndex = 67;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(416, 68);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 66;
            this.LblS2.Text = "*";
            // 
            // LblEmployeeName
            // 
            this.LblEmployeeName.AutoSize = true;
            this.LblEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeName.Location = new System.Drawing.Point(86, 102);
            this.LblEmployeeName.Name = "LblEmployeeName";
            this.LblEmployeeName.Size = new System.Drawing.Size(117, 18);
            this.LblEmployeeName.TabIndex = 65;
            this.LblEmployeeName.Text = "Employee Name :";
            // 
            // LblDepartmentName
            // 
            this.LblDepartmentName.AutoSize = true;
            this.LblDepartmentName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDepartmentName.Location = new System.Drawing.Point(116, 66);
            this.LblDepartmentName.Name = "LblDepartmentName";
            this.LblDepartmentName.Size = new System.Drawing.Size(90, 18);
            this.LblDepartmentName.TabIndex = 63;
            this.LblDepartmentName.Text = "Department :";
            // 
            // CmbUserType
            // 
            this.CmbUserType.BackColor = System.Drawing.SystemColors.Window;
            this.CmbUserType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbUserType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbUserType.FormattingEnabled = true;
            this.CmbUserType.Items.AddRange(new object[] {
            "Admin",
            "User",
            "Guest"});
            this.CmbUserType.Location = new System.Drawing.Point(209, 26);
            this.CmbUserType.Name = "CmbUserType";
            this.CmbUserType.Size = new System.Drawing.Size(126, 26);
            this.CmbUserType.TabIndex = 0;
            this.CmbUserType.Tag = "S User Type";
            this.CmbUserType.SelectedIndexChanged += new System.EventHandler(this.CmbUserType_SelectedIndexChanged);
            // 
            // LblUserType
            // 
            this.LblUserType.AutoSize = true;
            this.LblUserType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblUserType.Location = new System.Drawing.Point(127, 30);
            this.LblUserType.Name = "LblUserType";
            this.LblUserType.Size = new System.Drawing.Size(75, 18);
            this.LblUserType.TabIndex = 61;
            this.LblUserType.Text = "User Type :";
            // 
            // LblOldPassword
            // 
            this.LblOldPassword.AutoSize = true;
            this.LblOldPassword.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblOldPassword.Location = new System.Drawing.Point(104, 174);
            this.LblOldPassword.Name = "LblOldPassword";
            this.LblOldPassword.Size = new System.Drawing.Size(99, 18);
            this.LblOldPassword.TabIndex = 80;
            this.LblOldPassword.Text = "Old Password :";
            this.LblOldPassword.Visible = false;
            // 
            // LblNewPassword
            // 
            this.LblNewPassword.AutoSize = true;
            this.LblNewPassword.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblNewPassword.Location = new System.Drawing.Point(97, 210);
            this.LblNewPassword.Name = "LblNewPassword";
            this.LblNewPassword.Size = new System.Drawing.Size(106, 18);
            this.LblNewPassword.TabIndex = 82;
            this.LblNewPassword.Text = "New Password :";
            this.LblNewPassword.Visible = false;
            // 
            // TxtPassword
            // 
            this.TxtPassword.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPassword.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPassword.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPassword.Location = new System.Drawing.Point(209, 171);
            this.TxtPassword.MaxLength = 100;
            this.TxtPassword.Name = "TxtPassword";
            this.TxtPassword.PasswordChar = '*';
            this.TxtPassword.Size = new System.Drawing.Size(200, 26);
            this.TxtPassword.TabIndex = 4;
            this.TxtPassword.Tag = "S Password";
            this.TxtPassword.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPassword_KeyPress);
            // 
            // TxtOldPassword
            // 
            this.TxtOldPassword.BackColor = System.Drawing.SystemColors.Window;
            this.TxtOldPassword.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOldPassword.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOldPassword.Location = new System.Drawing.Point(209, 171);
            this.TxtOldPassword.MaxLength = 100;
            this.TxtOldPassword.Name = "TxtOldPassword";
            this.TxtOldPassword.PasswordChar = '*';
            this.TxtOldPassword.Size = new System.Drawing.Size(200, 26);
            this.TxtOldPassword.TabIndex = 79;
            this.TxtOldPassword.Tag = "";
            this.TxtOldPassword.Visible = false;
            this.TxtOldPassword.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtOldPassword_KeyDown);
            this.TxtOldPassword.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtOldPassword_KeyPress);
            this.TxtOldPassword.Validated += new System.EventHandler(this.TxtOldPassword_Validated);
            // 
            // TxtConfirmPassword
            // 
            this.TxtConfirmPassword.BackColor = System.Drawing.SystemColors.Window;
            this.TxtConfirmPassword.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtConfirmPassword.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtConfirmPassword.Location = new System.Drawing.Point(209, 207);
            this.TxtConfirmPassword.MaxLength = 100;
            this.TxtConfirmPassword.Name = "TxtConfirmPassword";
            this.TxtConfirmPassword.PasswordChar = '*';
            this.TxtConfirmPassword.Size = new System.Drawing.Size(200, 26);
            this.TxtConfirmPassword.TabIndex = 5;
            this.TxtConfirmPassword.Tag = "S Confirm Password";
            this.TxtConfirmPassword.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtConfirmPassword_KeyPress);
            this.TxtConfirmPassword.Validated += new System.EventHandler(this.TxtConfirmPassword_Validated);
            // 
            // TxtNewPassword
            // 
            this.TxtNewPassword.BackColor = System.Drawing.SystemColors.Window;
            this.TxtNewPassword.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtNewPassword.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtNewPassword.Location = new System.Drawing.Point(209, 207);
            this.TxtNewPassword.MaxLength = 100;
            this.TxtNewPassword.Name = "TxtNewPassword";
            this.TxtNewPassword.PasswordChar = '*';
            this.TxtNewPassword.Size = new System.Drawing.Size(200, 26);
            this.TxtNewPassword.TabIndex = 81;
            this.TxtNewPassword.Tag = "";
            this.TxtNewPassword.Visible = false;
            this.TxtNewPassword.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtNewPassword_KeyDown);
            this.TxtNewPassword.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtNewPassword_KeyPress);
            this.TxtNewPassword.Validated += new System.EventHandler(this.TxtNewPassword_Validated);
            // 
            // CmbDepartment
            // 
            this.CmbDepartment.BackColor = System.Drawing.SystemColors.Window;
            this.CmbDepartment.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbDepartment.FormattingEnabled = true;
            this.CmbDepartment.Location = new System.Drawing.Point(209, 62);
            this.CmbDepartment.Name = "CmbDepartment";
            this.CmbDepartment.Size = new System.Drawing.Size(200, 26);
            this.CmbDepartment.TabIndex = 1;
            this.CmbDepartment.Tag = "S Department";
            this.CmbDepartment.SelectedIndexChanged += new System.EventHandler(this.CmbDepartment_SelectedIndexChanged);
            this.CmbDepartment.Enter += new System.EventHandler(this.CmbDepartment_Enter);
            this.CmbDepartment.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbDepartment_KeyDown);
            this.CmbDepartment.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbDepartment_KeyPress);
            // 
            // TxtDepartmentCode
            // 
            this.TxtDepartmentCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDepartmentCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDepartmentCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDepartmentCode.Location = new System.Drawing.Point(209, 62);
            this.TxtDepartmentCode.MaxLength = 100;
            this.TxtDepartmentCode.Name = "TxtDepartmentCode";
            this.TxtDepartmentCode.Size = new System.Drawing.Size(200, 26);
            this.TxtDepartmentCode.TabIndex = 88;
            this.TxtDepartmentCode.Tag = "";
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(209, 100);
            this.TxtEmployeeName.MaxLength = 100;
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.Size = new System.Drawing.Size(200, 26);
            this.TxtEmployeeName.TabIndex = 2;
            this.TxtEmployeeName.Tag = "S Employee Name";
            this.TxtEmployeeName.DoubleClick += new System.EventHandler(this.TxtEmployeeName_DoubleClick);
            this.TxtEmployeeName.Enter += new System.EventHandler(this.TxtEmployeeName_Enter);
            this.TxtEmployeeName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeName_KeyDown);
            this.TxtEmployeeName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeName_KeyPress);
            this.TxtEmployeeName.Leave += new System.EventHandler(this.TxtEmployeeName_Leave);
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(209, 100);
            this.TxtEmployeeCode.MaxLength = 100;
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.Size = new System.Drawing.Size(200, 26);
            this.TxtEmployeeCode.TabIndex = 87;
            this.TxtEmployeeCode.Tag = "";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.LblSHelp);
            this.Edit.Controls.Add(this.LblSEmployeeName);
            this.Edit.Controls.Add(this.CmbSUserType);
            this.Edit.Controls.Add(this.LblSUserType);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.GrdCreateAccount);
            this.Edit.Controls.Add(this.TxtSEmployeeName);
            this.Edit.Controls.Add(this.TxtSEmployeeCode);
            this.Edit.Location = new System.Drawing.Point(4, 27);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(600, 411);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // LblSHelp
            // 
            this.LblSHelp.AutoSize = true;
            this.LblSHelp.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblSHelp.Location = new System.Drawing.Point(358, 57);
            this.LblSHelp.Name = "LblSHelp";
            this.LblSHelp.Size = new System.Drawing.Size(113, 18);
            this.LblSHelp.TabIndex = 69;
            this.LblSHelp.Text = "Press F1 For Help";
            this.LblSHelp.Visible = false;
            // 
            // LblSEmployeeName
            // 
            this.LblSEmployeeName.AutoSize = true;
            this.LblSEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSEmployeeName.Location = new System.Drawing.Point(29, 56);
            this.LblSEmployeeName.Name = "LblSEmployeeName";
            this.LblSEmployeeName.Size = new System.Drawing.Size(117, 18);
            this.LblSEmployeeName.TabIndex = 67;
            this.LblSEmployeeName.Text = "Employee Name :";
            // 
            // CmbSUserType
            // 
            this.CmbSUserType.BackColor = System.Drawing.SystemColors.Window;
            this.CmbSUserType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbSUserType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbSUserType.FormattingEnabled = true;
            this.CmbSUserType.Items.AddRange(new object[] {
            "Admin",
            "User",
            "Guest"});
            this.CmbSUserType.Location = new System.Drawing.Point(152, 19);
            this.CmbSUserType.Name = "CmbSUserType";
            this.CmbSUserType.Size = new System.Drawing.Size(126, 26);
            this.CmbSUserType.TabIndex = 0;
            this.CmbSUserType.Tag = "";
            this.CmbSUserType.SelectedIndexChanged += new System.EventHandler(this.CmbSUserType_SelectedIndexChanged);
            // 
            // LblSUserType
            // 
            this.LblSUserType.AutoSize = true;
            this.LblSUserType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSUserType.Location = new System.Drawing.Point(70, 24);
            this.LblSUserType.Name = "LblSUserType";
            this.LblSUserType.Size = new System.Drawing.Size(75, 18);
            this.LblSUserType.TabIndex = 63;
            this.LblSUserType.Text = "User Type :";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(496, 15);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 3;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdCreateAccount
            // 
            this.GrdCreateAccount.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdCreateAccount.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdCreateAccount.ColumnHeadersHeight = 40;
            this.GrdCreateAccount.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdCreateAccount.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.UserType,
            this.Department,
            this.EmployeeName,
            this.GrdEdit,
            this.GrdDelete,
            this.UserName});
            this.GrdCreateAccount.GridColor = System.Drawing.Color.Black;
            this.GrdCreateAccount.Location = new System.Drawing.Point(10, 91);
            this.GrdCreateAccount.Name = "GrdCreateAccount";
            this.GrdCreateAccount.RowHeadersWidth = 70;
            this.GrdCreateAccount.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdCreateAccount.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdCreateAccount.Size = new System.Drawing.Size(582, 262);
            this.GrdCreateAccount.TabIndex = 2;
            this.GrdCreateAccount.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdCreateAccount_CellContentClick);
            this.GrdCreateAccount.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdCreateAccount_RowsAdded);
            this.GrdCreateAccount.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdCreateAccount_RowsRemoved);
            // 
            // UserType
            // 
            this.UserType.HeaderText = "User Type";
            this.UserType.Name = "UserType";
            this.UserType.ReadOnly = true;
            this.UserType.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.UserType.Width = 75;
            // 
            // Department
            // 
            this.Department.HeaderText = "Department";
            this.Department.Name = "Department";
            this.Department.ReadOnly = true;
            this.Department.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Department.Width = 150;
            // 
            // EmployeeName
            // 
            this.EmployeeName.HeaderText = "Employee Name";
            this.EmployeeName.Name = "EmployeeName";
            this.EmployeeName.ReadOnly = true;
            this.EmployeeName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeName.Width = 175;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Width = 50;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Width = 50;
            // 
            // UserName
            // 
            this.UserName.HeaderText = "UserName";
            this.UserName.Name = "UserName";
            this.UserName.ReadOnly = true;
            this.UserName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.UserName.Visible = false;
            // 
            // TxtSEmployeeName
            // 
            this.TxtSEmployeeName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSEmployeeName.Location = new System.Drawing.Point(152, 54);
            this.TxtSEmployeeName.MaxLength = 100;
            this.TxtSEmployeeName.Name = "TxtSEmployeeName";
            this.TxtSEmployeeName.Size = new System.Drawing.Size(200, 26);
            this.TxtSEmployeeName.TabIndex = 1;
            this.TxtSEmployeeName.Tag = "";
            this.TxtSEmployeeName.TextChanged += new System.EventHandler(this.TxtSEmployeeName_TextChanged);
            this.TxtSEmployeeName.DoubleClick += new System.EventHandler(this.TxtSEmployeeName_DoubleClick);
            this.TxtSEmployeeName.Enter += new System.EventHandler(this.TxtSEmployeeName_Enter);
            this.TxtSEmployeeName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEmployeeName_KeyDown);
            this.TxtSEmployeeName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEmployeeName_KeyPress);
            this.TxtSEmployeeName.Leave += new System.EventHandler(this.TxtSEmployeeName_Leave);
            // 
            // TxtSEmployeeCode
            // 
            this.TxtSEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEmployeeCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSEmployeeCode.Location = new System.Drawing.Point(152, 54);
            this.TxtSEmployeeCode.MaxLength = 100;
            this.TxtSEmployeeCode.Name = "TxtSEmployeeCode";
            this.TxtSEmployeeCode.Size = new System.Drawing.Size(200, 26);
            this.TxtSEmployeeCode.TabIndex = 68;
            this.TxtSEmployeeCode.Tag = "";
            // 
            // MainTree
            // 
            this.MainTree.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.MainTree.CheckBoxes = true;
            this.MainTree.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.MainTree.Location = new System.Drawing.Point(611, 29);
            this.MainTree.Name = "MainTree";
            treeNode1.Name = "Payroll";
            treeNode1.Text = "Payroll";
            treeNode2.Name = "Accounts";
            treeNode2.Text = "Accounts";
            treeNode3.Name = "PersonalProfile";
            treeNode3.Text = "Personal Profile";
            treeNode4.Name = "Purchase";
            treeNode4.Text = "Purchase";
            treeNode5.Name = "Sales";
            treeNode5.Text = "Sales";
            treeNode6.Name = "Stores";
            treeNode6.Text = "Stores";
            treeNode7.Name = "Production";
            treeNode7.Text = "Production";
            treeNode8.Name = "Quality";
            treeNode8.Text = "Quality";
            treeNode9.Name = "UserRights";
            treeNode9.Text = "User Rights";
            this.MainTree.Nodes.AddRange(new System.Windows.Forms.TreeNode[] {
            treeNode9});
            this.MainTree.Size = new System.Drawing.Size(162, 350);
            this.MainTree.TabIndex = 1;
            this.MainTree.AfterCheck += new System.Windows.Forms.TreeViewEventHandler(this.MainTree_AfterCheck);
            this.MainTree.AfterSelect += new System.Windows.Forms.TreeViewEventHandler(this.MainTree_AfterSelect);
            // 
            // SubTree
            // 
            this.SubTree.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.SubTree.CheckBoxes = true;
            this.SubTree.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.SubTree.Location = new System.Drawing.Point(780, 29);
            this.SubTree.Name = "SubTree";
            this.SubTree.Size = new System.Drawing.Size(210, 350);
            this.SubTree.TabIndex = 2;
            this.SubTree.AfterCheck += new System.Windows.Forms.TreeViewEventHandler(this.SubTree_AfterCheck);
            this.SubTree.AfterSelect += new System.Windows.Forms.TreeViewEventHandler(this.SubTree_AfterSelect);
            // 
            // ChkUpdate
            // 
            this.ChkUpdate.AutoSize = true;
            this.ChkUpdate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkUpdate.Location = new System.Drawing.Point(737, 326);
            this.ChkUpdate.Name = "ChkUpdate";
            this.ChkUpdate.Size = new System.Drawing.Size(72, 22);
            this.ChkUpdate.TabIndex = 3;
            this.ChkUpdate.Text = "Update";
            this.ChkUpdate.UseVisualStyleBackColor = true;
            this.ChkUpdate.Visible = false;
            // 
            // ChkDelete
            // 
            this.ChkDelete.AutoSize = true;
            this.ChkDelete.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkDelete.Location = new System.Drawing.Point(815, 326);
            this.ChkDelete.Name = "ChkDelete";
            this.ChkDelete.Size = new System.Drawing.Size(69, 22);
            this.ChkDelete.TabIndex = 4;
            this.ChkDelete.Text = "Delete";
            this.ChkDelete.UseVisualStyleBackColor = true;
            this.ChkDelete.Visible = false;
            // 
            // BtnCancel2
            // 
            this.BtnCancel2.BackColor = System.Drawing.Color.White;
            this.BtnCancel2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel2.BackgroundImage")));
            this.BtnCancel2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel2.ForeColor = System.Drawing.Color.White;
            this.BtnCancel2.Location = new System.Drawing.Point(815, 385);
            this.BtnCancel2.Name = "BtnCancel2";
            this.BtnCancel2.Size = new System.Drawing.Size(101, 34);
            this.BtnCancel2.TabIndex = 10;
            this.BtnCancel2.Text = "Ca&ncel";
            this.BtnCancel2.UseVisualStyleBackColor = false;
            this.BtnCancel2.Click += new System.EventHandler(this.BtnCancel2_Click);
            // 
            // BtnOk
            // 
            this.BtnOk.BackColor = System.Drawing.Color.White;
            this.BtnOk.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnOk.BackgroundImage")));
            this.BtnOk.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnOk.ForeColor = System.Drawing.Color.White;
            this.BtnOk.Location = new System.Drawing.Point(716, 385);
            this.BtnOk.Name = "BtnOk";
            this.BtnOk.Size = new System.Drawing.Size(100, 34);
            this.BtnOk.TabIndex = 9;
            this.BtnOk.Text = "&Ok";
            this.BtnOk.UseVisualStyleBackColor = false;
            this.BtnOk.Click += new System.EventHandler(this.BtnOk_Click);
            // 
            // FrmCreateAccount
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(994, 444);
            this.Controls.Add(this.TbCtrlCreateAccount);
            this.Controls.Add(this.BtnCancel2);
            this.Controls.Add(this.BtnOk);
            this.Controls.Add(this.SubTree);
            this.Controls.Add(this.MainTree);
            this.Controls.Add(this.ChkDelete);
            this.Controls.Add(this.ChkUpdate);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCreateAccount";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Create Account";
            this.Activated += new System.EventHandler(this.FrmCreateAccount_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCreateAccount_FormClosing);
            this.Load += new System.EventHandler(this.FrmCreateAccount_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmCreateAccount_KeyPress);
            this.TbCtrlCreateAccount.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCreateAccount)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlCreateAccount;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.ComboBox CmbUserType;
        private System.Windows.Forms.Label LblUserType;
        private System.Windows.Forms.Label LblDepartmentName;
        private System.Windows.Forms.ComboBox CmbDepartment;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblEmployeeName;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private System.Windows.Forms.Label LblConfirmPassword;
        private System.Windows.Forms.TextBox TxtConfirmPassword;
        private System.Windows.Forms.Label LblPassword;
        private System.Windows.Forms.TextBox TxtPassword;
        private System.Windows.Forms.Label LblUserName;
        private System.Windows.Forms.TextBox TxtUserName;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblS6;
        private System.Windows.Forms.Label LblS5;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label LblConfirmNewPassword;
        private System.Windows.Forms.TextBox TxtConfirmNewPassword;
        private System.Windows.Forms.Label LblNewPassword;
        private System.Windows.Forms.TextBox TxtNewPassword;
        private System.Windows.Forms.Label LblOldPassword;
        private System.Windows.Forms.TextBox TxtOldPassword;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox TxtDepartmentCode;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private DataGridViewEx GrdCreateAccount;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.ComboBox CmbSUserType;
        private System.Windows.Forms.Label LblSUserType;
        private System.Windows.Forms.Label LblSEmployeeName;
        private System.Windows.Forms.TextBox TxtSEmployeeName;
        private System.Windows.Forms.CheckBox ChkInActive;
        private System.Windows.Forms.TextBox TxtSEmployeeCode;
        private System.Windows.Forms.Label LblSHelp;
        private System.Windows.Forms.DataGridViewTextBoxColumn UserType;
        private System.Windows.Forms.DataGridViewTextBoxColumn Department;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeName;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.DataGridViewTextBoxColumn UserName;
        private System.Windows.Forms.Button BtnAuthentication;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.TreeView MainTree;
        private System.Windows.Forms.TreeView SubTree;
        private System.Windows.Forms.CheckBox ChkUpdate;
        private System.Windows.Forms.CheckBox ChkDelete;
        private System.Windows.Forms.Button BtnCancel2;
        private System.Windows.Forms.Button BtnOk;
    }
}