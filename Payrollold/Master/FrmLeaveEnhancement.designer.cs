namespace SWOT_MFG
{
    partial class FrmLeaveEnhancement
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLeaveEnhancement));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblDesignationCode = new System.Windows.Forms.Label();
            this.TxtTransNo = new System.Windows.Forms.TextBox();
            this.TxtEmpName = new System.Windows.Forms.TextBox();
            this.LblSLocation = new System.Windows.Forms.Label();
            this.TxtSLocation = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.CmbLeaveType = new System.Windows.Forms.ComboBox();
            this.TxtDepartName = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtEffDate = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label10 = new System.Windows.Forms.Label();
            this.TxtDepart = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.LblHp1 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtNoOfLeave = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtLeaBal = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtEmpCode = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTransDate = new System.Windows.Forms.TextBox();
            this.LblDate = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtLeaEnAmt = new System.Windows.Forms.TextBox();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdEmpLocMap = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn4 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DesignationCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DesignationName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Grade = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEmpLocMap)).BeginInit();
            this.SuspendLayout();
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(728, 213);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // LblDesignationCode
            // 
            this.LblDesignationCode.AutoSize = true;
            this.LblDesignationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDesignationCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblDesignationCode.Location = new System.Drawing.Point(60, 26);
            this.LblDesignationCode.Name = "LblDesignationCode";
            this.LblDesignationCode.Size = new System.Drawing.Size(63, 15);
            this.LblDesignationCode.TabIndex = 4;
            this.LblDesignationCode.Text = "Trans No :";
            // 
            // TxtTransNo
            // 
            this.TxtTransNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTransNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTransNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTransNo.Location = new System.Drawing.Point(128, 23);
            this.TxtTransNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTransNo.MaxLength = 50;
            this.TxtTransNo.Name = "TxtTransNo";
            this.TxtTransNo.ReadOnly = true;
            this.TxtTransNo.Size = new System.Drawing.Size(110, 21);
            this.TxtTransNo.TabIndex = 1;
            this.TxtTransNo.Tag = "";
            this.TxtTransNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDesignationCode_KeyDown);
            // 
            // TxtEmpName
            // 
            this.TxtEmpName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmpName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmpName.Location = new System.Drawing.Point(216, 47);
            this.TxtEmpName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmpName.MaxLength = 100;
            this.TxtEmpName.Name = "TxtEmpName";
            this.TxtEmpName.ReadOnly = true;
            this.TxtEmpName.Size = new System.Drawing.Size(176, 21);
            this.TxtEmpName.TabIndex = 2;
            this.TxtEmpName.Tag = "";
            // 
            // LblSLocation
            // 
            this.LblSLocation.AutoSize = true;
            this.LblSLocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSLocation.Location = new System.Drawing.Point(83, 23);
            this.LblSLocation.Name = "LblSLocation";
            this.LblSLocation.Size = new System.Drawing.Size(100, 15);
            this.LblSLocation.TabIndex = 3;
            this.LblSLocation.Text = "Employee Code :";
            // 
            // TxtSLocation
            // 
            this.TxtSLocation.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSLocation.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLocation.Location = new System.Drawing.Point(186, 22);
            this.TxtSLocation.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSLocation.MaxLength = 50;
            this.TxtSLocation.Name = "TxtSLocation";
            this.TxtSLocation.Size = new System.Drawing.Size(199, 21);
            this.TxtSLocation.TabIndex = 0;
            this.TxtSLocation.Tag = "";
            this.TxtSLocation.TextChanged += new System.EventHandler(this.TxtSLocation_TextChanged);
            this.TxtSLocation.DoubleClick += new System.EventHandler(this.TxtSLocation_DoubleClick);
            this.TxtSLocation.Enter += new System.EventHandler(this.TxtSLocation_Enter);
            this.TxtSLocation.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSLocation_KeyDown);
            this.TxtSLocation.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSLocation_KeyPress);
            this.TxtSLocation.Leave += new System.EventHandler(this.TxtSLocation_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(388, 25);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // GrpAdd
            // 
            this.GrpAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.GrpAdd.Controls.Add(this.CmbLeaveType);
            this.GrpAdd.Controls.Add(this.TxtDepartName);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.TxtEffDate);
            this.GrpAdd.Controls.Add(this.label3);
            this.GrpAdd.Controls.Add(this.label10);
            this.GrpAdd.Controls.Add(this.TxtDepart);
            this.GrpAdd.Controls.Add(this.label9);
            this.GrpAdd.Controls.Add(this.LblHp1);
            this.GrpAdd.Controls.Add(this.label8);
            this.GrpAdd.Controls.Add(this.TxtNoOfLeave);
            this.GrpAdd.Controls.Add(this.label7);
            this.GrpAdd.Controls.Add(this.label5);
            this.GrpAdd.Controls.Add(this.TxtLeaBal);
            this.GrpAdd.Controls.Add(this.label4);
            this.GrpAdd.Controls.Add(this.TxtEmpCode);
            this.GrpAdd.Controls.Add(this.label6);
            this.GrpAdd.Controls.Add(this.dateTimePicker1);
            this.GrpAdd.Controls.Add(this.TxtTransDate);
            this.GrpAdd.Controls.Add(this.LblDate);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.LblDesignationCode);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.TxtTransNo);
            this.GrpAdd.Controls.Add(this.TxtEmpName);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.TxtLeaEnAmt);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(4, 3);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(855, 192);
            this.GrpAdd.TabIndex = 13;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // CmbLeaveType
            // 
            this.CmbLeaveType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbLeaveType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbLeaveType.FormattingEnabled = true;
            this.CmbLeaveType.Location = new System.Drawing.Point(127, 95);
            this.CmbLeaveType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbLeaveType.Name = "CmbLeaveType";
            this.CmbLeaveType.Size = new System.Drawing.Size(133, 23);
            this.CmbLeaveType.TabIndex = 7;
            this.CmbLeaveType.Tag = "";
            this.CmbLeaveType.SelectedIndexChanged += new System.EventHandler(this.CmbLeaveType_SelectedIndexChanged);
            this.CmbLeaveType.Enter += new System.EventHandler(this.CmbLeaveType_Enter);
            // 
            // TxtDepartName
            // 
            this.TxtDepartName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDepartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDepartName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDepartName.Location = new System.Drawing.Point(218, 71);
            this.TxtDepartName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDepartName.MaxLength = 50;
            this.TxtDepartName.Name = "TxtDepartName";
            this.TxtDepartName.ReadOnly = true;
            this.TxtDepartName.Size = new System.Drawing.Size(174, 21);
            this.TxtDepartName.TabIndex = 111;
            this.TxtDepartName.Tag = "";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(748, 52);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 108;
            this.label2.Text = "*";
            // 
            // TxtEffDate
            // 
            this.TxtEffDate.BackColor = System.Drawing.Color.White;
            this.TxtEffDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEffDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEffDate.Location = new System.Drawing.Point(653, 48);
            this.TxtEffDate.Name = "TxtEffDate";
            this.TxtEffDate.ReadOnly = true;
            this.TxtEffDate.Size = new System.Drawing.Size(91, 21);
            this.TxtEffDate.TabIndex = 4;
            this.TxtEffDate.Tag = "";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(551, 51);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(97, 15);
            this.label3.TabIndex = 105;
            this.label3.Text = "Date Of Joining :";
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(477, 98);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(171, 15);
            this.label10.TabIndex = 104;
            this.label10.Text = "Leave Enhancement Amount :";
            // 
            // TxtDepart
            // 
            this.TxtDepart.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDepart.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDepart.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDepart.Location = new System.Drawing.Point(128, 71);
            this.TxtDepart.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDepart.MaxLength = 50;
            this.TxtDepart.Name = "TxtDepart";
            this.TxtDepart.ReadOnly = true;
            this.TxtDepart.Size = new System.Drawing.Size(91, 21);
            this.TxtDepart.TabIndex = 5;
            this.TxtDepart.Tag = "";
            this.TxtDepart.TextChanged += new System.EventHandler(this.TxtDepart_TextChanged);
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Blue;
            this.label9.Location = new System.Drawing.Point(397, 50);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(12, 15);
            this.label9.TabIndex = 98;
            this.label9.Text = "*";
            // 
            // LblHp1
            // 
            this.LblHp1.AutoSize = true;
            this.LblHp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHp1.Location = new System.Drawing.Point(410, 50);
            this.LblHp1.Name = "LblHp1";
            this.LblHp1.Size = new System.Drawing.Size(105, 15);
            this.LblHp1.TabIndex = 97;
            this.LblHp1.Text = "Press F1 For Help";
            this.LblHp1.Visible = false;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label8.Location = new System.Drawing.Point(43, 124);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(80, 15);
            this.label8.TabIndex = 96;
            this.label8.Text = "No Of Leave :";
            // 
            // TxtNoOfLeave
            // 
            this.TxtNoOfLeave.BackColor = System.Drawing.SystemColors.Window;
            this.TxtNoOfLeave.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtNoOfLeave.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtNoOfLeave.Location = new System.Drawing.Point(128, 121);
            this.TxtNoOfLeave.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtNoOfLeave.MaxLength = 50;
            this.TxtNoOfLeave.Multiline = true;
            this.TxtNoOfLeave.Name = "TxtNoOfLeave";
            this.TxtNoOfLeave.Size = new System.Drawing.Size(110, 21);
            this.TxtNoOfLeave.TabIndex = 9;
            this.TxtNoOfLeave.Tag = "N No Of Leave";
            this.TxtNoOfLeave.Text = "0";
            this.TxtNoOfLeave.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtNoOfLeave_KeyPress);
            this.TxtNoOfLeave.Validated += new System.EventHandler(this.TxtNoOfLeave_Validated);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label7.Location = new System.Drawing.Point(48, 96);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(75, 15);
            this.label7.TabIndex = 90;
            this.label7.Text = "Leave Type :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label5.Location = new System.Drawing.Point(554, 73);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(94, 15);
            this.label5.TabIndex = 88;
            this.label5.Text = "Leave Balance :";
            // 
            // TxtLeaBal
            // 
            this.TxtLeaBal.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLeaBal.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLeaBal.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLeaBal.Location = new System.Drawing.Point(653, 72);
            this.TxtLeaBal.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtLeaBal.MaxLength = 50;
            this.TxtLeaBal.Name = "TxtLeaBal";
            this.TxtLeaBal.ReadOnly = true;
            this.TxtLeaBal.Size = new System.Drawing.Size(110, 21);
            this.TxtLeaBal.TabIndex = 6;
            this.TxtLeaBal.Tag = "N Leave Balance";
            this.TxtLeaBal.Text = "0.00";
            this.TxtLeaBal.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtLeaBal.TextChanged += new System.EventHandler(this.TxtLeaBal_TextChanged);
            this.TxtLeaBal.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLeaBal_KeyPress);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label4.Location = new System.Drawing.Point(23, 50);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(100, 15);
            this.label4.TabIndex = 86;
            this.label4.Text = "Employee Code :";
            // 
            // TxtEmpCode
            // 
            this.TxtEmpCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmpCode.Location = new System.Drawing.Point(128, 47);
            this.TxtEmpCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmpCode.MaxLength = 50;
            this.TxtEmpCode.Name = "TxtEmpCode";
            this.TxtEmpCode.ReadOnly = true;
            this.TxtEmpCode.Size = new System.Drawing.Size(89, 21);
            this.TxtEmpCode.TabIndex = 3;
            this.TxtEmpCode.Tag = "S Employee Code";
            this.TxtEmpCode.TextChanged += new System.EventHandler(this.TxtEmpCode_TextChanged);
            this.TxtEmpCode.DoubleClick += new System.EventHandler(this.TxtEmpCode_DoubleClick);
            this.TxtEmpCode.Enter += new System.EventHandler(this.TxtEmpCode_Enter);
            this.TxtEmpCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmpCode_KeyDown);
            this.TxtEmpCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmpCode_KeyPress);
            this.TxtEmpCode.Leave += new System.EventHandler(this.TxtEmpCode_Leave);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(748, 26);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(12, 15);
            this.label6.TabIndex = 84;
            this.label6.Text = "*";
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Enabled = false;
            this.dateTimePicker1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker1.Location = new System.Drawing.Point(725, 24);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(20, 21);
            this.dateTimePicker1.TabIndex = 83;
            this.dateTimePicker1.Visible = false;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // TxtTransDate
            // 
            this.TxtTransDate.BackColor = System.Drawing.Color.White;
            this.TxtTransDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTransDate.Enabled = false;
            this.TxtTransDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTransDate.Location = new System.Drawing.Point(653, 24);
            this.TxtTransDate.Name = "TxtTransDate";
            this.TxtTransDate.ReadOnly = true;
            this.TxtTransDate.Size = new System.Drawing.Size(92, 21);
            this.TxtTransDate.TabIndex = 2;
            this.TxtTransDate.Tag = "";
            this.TxtTransDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEntDate_KeyPress);
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.Location = new System.Drawing.Point(575, 27);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(73, 15);
            this.LblDate.TabIndex = 81;
            this.LblDate.Text = "Trans Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(45, 73);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(78, 15);
            this.label1.TabIndex = 20;
            this.label1.Text = "Department :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(428, 147);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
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
            this.BtnSubmit.Location = new System.Drawing.Point(327, 147);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 10;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtLeaEnAmt
            // 
            this.TxtLeaEnAmt.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLeaEnAmt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLeaEnAmt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLeaEnAmt.Location = new System.Drawing.Point(653, 96);
            this.TxtLeaEnAmt.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtLeaEnAmt.MaxLength = 50;
            this.TxtLeaEnAmt.Name = "TxtLeaEnAmt";
            this.TxtLeaEnAmt.Size = new System.Drawing.Size(110, 21);
            this.TxtLeaEnAmt.TabIndex = 8;
            this.TxtLeaEnAmt.Tag = "";
            this.TxtLeaEnAmt.Text = "0.00";
            this.TxtLeaEnAmt.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtLeaEnAmt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLeaEnAmt_KeyPress);
            // 
            // GrpEdit
            // 
            this.GrpEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.GrpEdit.Controls.Add(this.LblSLocation);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.TxtSLocation);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.GrdEmpLocMap);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(4, 202);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(855, 322);
            this.GrpEdit.TabIndex = 14;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(587, 15);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdEmpLocMap
            // 
            this.GrdEmpLocMap.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEmpLocMap.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdEmpLocMap.ColumnHeadersHeight = 40;
            this.GrdEmpLocMap.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdEmpLocMap.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column2,
            this.Column1,
            this.DesignationCode,
            this.DesignationName,
            this.Grade,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdEmpLocMap.GridColor = System.Drawing.Color.Black;
            this.GrdEmpLocMap.Location = new System.Drawing.Point(63, 53);
            this.GrdEmpLocMap.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdEmpLocMap.Name = "GrdEmpLocMap";
            this.GrdEmpLocMap.RowHeadersWidth = 70;
            this.GrdEmpLocMap.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdEmpLocMap.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdEmpLocMap.Size = new System.Drawing.Size(744, 252);
            this.GrdEmpLocMap.TabIndex = 1;
            this.GrdEmpLocMap.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdEmpLocMap_CellContentClick);
            this.GrdEmpLocMap.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdDesignation_RowsAdded);
            this.GrdEmpLocMap.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdDesignation_RowsRemoved);
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.ToolTipText = "Edit";
            this.dataGridViewImageColumn1.Width = 60;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.ToolTipText = "Delete";
            this.dataGridViewImageColumn2.Width = 60;
            // 
            // dataGridViewImageColumn3
            // 
            this.dataGridViewImageColumn3.HeaderText = "Edit";
            this.dataGridViewImageColumn3.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn3.Image")));
            this.dataGridViewImageColumn3.Name = "dataGridViewImageColumn3";
            this.dataGridViewImageColumn3.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn3.ToolTipText = "Edit";
            this.dataGridViewImageColumn3.Width = 60;
            // 
            // dataGridViewImageColumn4
            // 
            this.dataGridViewImageColumn4.HeaderText = "Delete";
            this.dataGridViewImageColumn4.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn4.Image")));
            this.dataGridViewImageColumn4.Name = "dataGridViewImageColumn4";
            this.dataGridViewImageColumn4.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn4.ToolTipText = "Delete";
            this.dataGridViewImageColumn4.Width = 60;
            // 
            // Column2
            // 
            this.Column2.DataPropertyName = "TransNo";
            this.Column2.HeaderText = "Entry No";
            this.Column2.Name = "Column2";
            this.Column2.Visible = false;
            this.Column2.Width = 80;
            // 
            // Column1
            // 
            this.Column1.DataPropertyName = "EmpCode";
            this.Column1.HeaderText = "Employee Code";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.Width = 120;
            // 
            // DesignationCode
            // 
            this.DesignationCode.DataPropertyName = "EmployeeName";
            this.DesignationCode.HeaderText = "Employee Name";
            this.DesignationCode.Name = "DesignationCode";
            this.DesignationCode.ReadOnly = true;
            this.DesignationCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DesignationCode.Width = 150;
            // 
            // DesignationName
            // 
            this.DesignationName.DataPropertyName = "Department";
            this.DesignationName.HeaderText = "Department";
            this.DesignationName.Name = "DesignationName";
            this.DesignationName.ReadOnly = true;
            this.DesignationName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DesignationName.Width = 130;
            // 
            // Grade
            // 
            this.Grade.DataPropertyName = "DateOfJoining";
            this.Grade.HeaderText = "Joining Date";
            this.Grade.Name = "Grade";
            this.Grade.ReadOnly = true;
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
            // FrmLeaveEnhancement
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(865, 530);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmLeaveEnhancement";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Leave Enhancement";
            this.Activated += new System.EventHandler(this.FrmDesignation_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmDesignation_FormClosing);
            this.Load += new System.EventHandler(this.FrmDesignation_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmDesignation_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEmpLocMap)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblDesignationCode;
        private System.Windows.Forms.TextBox TxtTransNo;
        private System.Windows.Forms.TextBox TxtEmpName;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSLocation;
        private System.Windows.Forms.TextBox TxtSLocation;
        private System.Windows.Forms.Label LblHelp;
        private DataGridViewEx GrdEmpLocMap;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox TxtTransDate;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtEmpCode;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtLeaBal;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox TxtNoOfLeave;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label LblHp1;
        private System.Windows.Forms.TextBox TxtDepart;
        private System.Windows.Forms.TextBox TxtLeaEnAmt;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn3;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn4;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtEffDate;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtDepartName;
        private System.Windows.Forms.ComboBox CmbLeaveType;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationName;
        private System.Windows.Forms.DataGridViewTextBoxColumn Grade;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}