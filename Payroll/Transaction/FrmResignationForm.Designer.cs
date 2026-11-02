namespace SWOT_MFG
{
    partial class FrmResignationForm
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmResignationForm));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TpResignationForm = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtDtOfRel = new System.Windows.Forms.TextBox();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.richTxtDescription = new System.Windows.Forms.RichTextBox();
            this.TxtSubject = new System.Windows.Forms.TextBox();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.LblResignationNo = new System.Windows.Forms.Label();
            this.LblSubject = new System.Windows.Forms.Label();
            this.LblEmployeeName = new System.Windows.Forms.Label();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.LblEmployeeCode = new System.Windows.Forms.Label();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.LblResignationDate = new System.Windows.Forms.Label();
            this.TxtResignationNo = new System.Windows.Forms.TextBox();
            this.TxtResignationDate = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP4 = new System.Windows.Forms.DateTimePicker();
            this.DTP3 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblSResignationNo = new System.Windows.Forms.Label();
            this.TxtSResignationNo = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdResignationForm = new SWOT_MFG.DataGridViewEx();
            this.ResignationNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ResignationDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.TpResignationForm.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdResignationForm)).BeginInit();
            this.SuspendLayout();
            // 
            // TpResignationForm
            // 
            this.TpResignationForm.Controls.Add(this.Add);
            this.TpResignationForm.Controls.Add(this.Edit);
            this.TpResignationForm.Location = new System.Drawing.Point(3, 2);
            this.TpResignationForm.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TpResignationForm.Name = "TpResignationForm";
            this.TpResignationForm.SelectedIndex = 0;
            this.TpResignationForm.Size = new System.Drawing.Size(734, 390);
            this.TpResignationForm.TabIndex = 25;
            this.TpResignationForm.SelectedIndexChanged += new System.EventHandler(this.TpResignationForm_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtDtOfRel);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.richTxtDescription);
            this.Add.Controls.Add(this.TxtSubject);
            this.Add.Controls.Add(this.TxtAccountYear);
            this.Add.Controls.Add(this.LblResignationNo);
            this.Add.Controls.Add(this.LblSubject);
            this.Add.Controls.Add(this.LblEmployeeName);
            this.Add.Controls.Add(this.TxtEmployeeName);
            this.Add.Controls.Add(this.LblEmployeeCode);
            this.Add.Controls.Add(this.TxtEmployeeCode);
            this.Add.Controls.Add(this.LblResignationDate);
            this.Add.Controls.Add(this.TxtResignationNo);
            this.Add.Controls.Add(this.TxtResignationDate);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(726, 362);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(262, 65);
            this.DTP1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 141;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(4, 68);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(165, 15);
            this.label1.TabIndex = 44;
            this.label1.Text = "Expected  Date Of Relieving :";
            // 
            // TxtDtOfRel
            // 
            this.TxtDtOfRel.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDtOfRel.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDtOfRel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDtOfRel.Location = new System.Drawing.Point(170, 65);
            this.TxtDtOfRel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDtOfRel.MaxLength = 100;
            this.TxtDtOfRel.Name = "TxtDtOfRel";
            this.TxtDtOfRel.Size = new System.Drawing.Size(110, 21);
            this.TxtDtOfRel.TabIndex = 43;
            this.TxtDtOfRel.Tag = "D Resignation Date";
            this.TxtDtOfRel.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDtOfRel_KeyPress);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(586, 329);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 42;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(666, 148);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 38;
            this.LblS2.Text = "*";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(666, 104);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 37;
            this.LblS1.Text = "*";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(264, 310);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 31;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(370, 310);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 32;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // richTxtDescription
            // 
            this.richTxtDescription.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.richTxtDescription.Location = new System.Drawing.Point(130, 146);
            this.richTxtDescription.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.richTxtDescription.Name = "richTxtDescription";
            this.richTxtDescription.Size = new System.Drawing.Size(532, 153);
            this.richTxtDescription.TabIndex = 30;
            this.richTxtDescription.Tag = "S Description";
            this.richTxtDescription.Text = "";
            this.richTxtDescription.KeyDown += new System.Windows.Forms.KeyEventHandler(this.richTxtDescription_KeyDown);
            // 
            // TxtSubject
            // 
            this.TxtSubject.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSubject.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubject.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubject.Location = new System.Drawing.Point(130, 101);
            this.TxtSubject.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSubject.MaxLength = 200;
            this.TxtSubject.Multiline = true;
            this.TxtSubject.Name = "TxtSubject";
            this.TxtSubject.Size = new System.Drawing.Size(532, 41);
            this.TxtSubject.TabIndex = 28;
            this.TxtSubject.Tag = "S Subject";
            this.TxtSubject.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSubject_KeyDown);
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(245, 8);
            this.TxtAccountYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(95, 21);
            this.TxtAccountYear.TabIndex = 24;
            this.TxtAccountYear.Tag = "S Leave Request No";
            // 
            // LblResignationNo
            // 
            this.LblResignationNo.AutoSize = true;
            this.LblResignationNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblResignationNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblResignationNo.Location = new System.Drawing.Point(72, 11);
            this.LblResignationNo.Name = "LblResignationNo";
            this.LblResignationNo.Size = new System.Drawing.Size(98, 15);
            this.LblResignationNo.TabIndex = 17;
            this.LblResignationNo.Text = "Resignation No :";
            // 
            // LblSubject
            // 
            this.LblSubject.AutoSize = true;
            this.LblSubject.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSubject.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSubject.Location = new System.Drawing.Point(72, 104);
            this.LblSubject.Name = "LblSubject";
            this.LblSubject.Size = new System.Drawing.Size(54, 15);
            this.LblSubject.TabIndex = 23;
            this.LblSubject.Text = "Subject :";
            // 
            // LblEmployeeName
            // 
            this.LblEmployeeName.AutoSize = true;
            this.LblEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeName.Location = new System.Drawing.Point(426, 38);
            this.LblEmployeeName.Name = "LblEmployeeName";
            this.LblEmployeeName.Size = new System.Drawing.Size(105, 15);
            this.LblEmployeeName.TabIndex = 14;
            this.LblEmployeeName.Text = "Employee Name :";
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(534, 35);
            this.TxtEmployeeName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmployeeName.MaxLength = 100;
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.ReadOnly = true;
            this.TxtEmployeeName.Size = new System.Drawing.Size(175, 21);
            this.TxtEmployeeName.TabIndex = 12;
            this.TxtEmployeeName.Tag = "S Employee Name";
            // 
            // LblEmployeeCode
            // 
            this.LblEmployeeCode.AutoSize = true;
            this.LblEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblEmployeeCode.Location = new System.Drawing.Point(69, 38);
            this.LblEmployeeCode.Name = "LblEmployeeCode";
            this.LblEmployeeCode.Size = new System.Drawing.Size(100, 15);
            this.LblEmployeeCode.TabIndex = 13;
            this.LblEmployeeCode.Text = "Employee Code :";
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(170, 35);
            this.TxtEmployeeCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmployeeCode.MaxLength = 50;
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.ReadOnly = true;
            this.TxtEmployeeCode.Size = new System.Drawing.Size(110, 21);
            this.TxtEmployeeCode.TabIndex = 11;
            this.TxtEmployeeCode.Tag = "S Employee Code";
            this.TxtEmployeeCode.DoubleClick += new System.EventHandler(this.TxtEmployeeCode_DoubleClick);
            this.TxtEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeCode_KeyDown);
            this.TxtEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeCode_KeyPress);
            // 
            // LblResignationDate
            // 
            this.LblResignationDate.AutoSize = true;
            this.LblResignationDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblResignationDate.Location = new System.Drawing.Point(423, 11);
            this.LblResignationDate.Name = "LblResignationDate";
            this.LblResignationDate.Size = new System.Drawing.Size(108, 15);
            this.LblResignationDate.TabIndex = 18;
            this.LblResignationDate.Text = "Resignation Date :";
            // 
            // TxtResignationNo
            // 
            this.TxtResignationNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtResignationNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtResignationNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtResignationNo.Location = new System.Drawing.Point(170, 8);
            this.TxtResignationNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtResignationNo.MaxLength = 50;
            this.TxtResignationNo.Name = "TxtResignationNo";
            this.TxtResignationNo.ReadOnly = true;
            this.TxtResignationNo.Size = new System.Drawing.Size(76, 21);
            this.TxtResignationNo.TabIndex = 15;
            this.TxtResignationNo.Tag = "S Resignation No";
            // 
            // TxtResignationDate
            // 
            this.TxtResignationDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtResignationDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtResignationDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtResignationDate.Location = new System.Drawing.Point(534, 8);
            this.TxtResignationDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtResignationDate.MaxLength = 100;
            this.TxtResignationDate.Name = "TxtResignationDate";
            this.TxtResignationDate.ReadOnly = true;
            this.TxtResignationDate.Size = new System.Drawing.Size(88, 21);
            this.TxtResignationDate.TabIndex = 16;
            this.TxtResignationDate.Tag = "D Resignation Date";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.LblSDate);
            this.Edit.Controls.Add(this.DTP4);
            this.Edit.Controls.Add(this.DTP3);
            this.Edit.Controls.Add(this.TxtTo);
            this.Edit.Controls.Add(this.TxtFrom);
            this.Edit.Controls.Add(this.LblTo);
            this.Edit.Controls.Add(this.LblFrom);
            this.Edit.Controls.Add(this.LblHelp);
            this.Edit.Controls.Add(this.LblSResignationNo);
            this.Edit.Controls.Add(this.TxtSResignationNo);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.GrdResignationForm);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(726, 362);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(242, 13);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(77, 15);
            this.LblSDate.TabIndex = 46;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // DTP4
            // 
            this.DTP4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP4.Location = new System.Drawing.Point(523, 10);
            this.DTP4.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP4.Name = "DTP4";
            this.DTP4.Size = new System.Drawing.Size(18, 21);
            this.DTP4.TabIndex = 45;
            this.DTP4.ValueChanged += new System.EventHandler(this.DTP4_ValueChanged);
            this.DTP4.Validated += new System.EventHandler(this.DTP4_Validated);
            // 
            // DTP3
            // 
            this.DTP3.CalendarFont = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP3.Location = new System.Drawing.Point(217, 10);
            this.DTP3.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP3.Name = "DTP3";
            this.DTP3.Size = new System.Drawing.Size(18, 21);
            this.DTP3.TabIndex = 44;
            this.DTP3.ValueChanged += new System.EventHandler(this.DTP3_ValueChanged);
            this.DTP3.Validated += new System.EventHandler(this.DTP3_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(453, 10);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTo.MaxLength = 100;
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(88, 21);
            this.TxtTo.TabIndex = 43;
            this.TxtTo.Tag = "";
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(147, 10);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtFrom.MaxLength = 100;
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(88, 21);
            this.TxtFrom.TabIndex = 42;
            this.TxtFrom.Tag = "";
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(423, 13);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 41;
            this.LblTo.Text = "To :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFrom.Location = new System.Drawing.Point(102, 13);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 40;
            this.LblFrom.Text = "From :";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(262, 44);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 38;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblSResignationNo
            // 
            this.LblSResignationNo.AutoSize = true;
            this.LblSResignationNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSResignationNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSResignationNo.Location = new System.Drawing.Point(46, 44);
            this.LblSResignationNo.Name = "LblSResignationNo";
            this.LblSResignationNo.Size = new System.Drawing.Size(98, 15);
            this.LblSResignationNo.TabIndex = 37;
            this.LblSResignationNo.Text = "Resignation No :";
            // 
            // TxtSResignationNo
            // 
            this.TxtSResignationNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSResignationNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSResignationNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSResignationNo.Location = new System.Drawing.Point(147, 41);
            this.TxtSResignationNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSResignationNo.MaxLength = 50;
            this.TxtSResignationNo.Name = "TxtSResignationNo";
            this.TxtSResignationNo.Size = new System.Drawing.Size(110, 21);
            this.TxtSResignationNo.TabIndex = 36;
            this.TxtSResignationNo.Tag = "";
            this.TxtSResignationNo.TextChanged += new System.EventHandler(this.TxtSResignationNo_TextChanged);
            this.TxtSResignationNo.DoubleClick += new System.EventHandler(this.TxtSResignationNo_DoubleClick);
            this.TxtSResignationNo.Enter += new System.EventHandler(this.TxtSResignationNo_Enter);
            this.TxtSResignationNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSResignationNo_KeyDown);
            this.TxtSResignationNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSResignationNo_KeyPress);
            this.TxtSResignationNo.Leave += new System.EventHandler(this.TxtSResignationNo_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(496, 36);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 3;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdResignationForm
            // 
            this.GrdResignationForm.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdResignationForm.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdResignationForm.ColumnHeadersHeight = 40;
            this.GrdResignationForm.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdResignationForm.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.ResignationNo,
            this.ResignationDate,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdResignationForm.GridColor = System.Drawing.Color.Black;
            this.GrdResignationForm.Location = new System.Drawing.Point(89, 74);
            this.GrdResignationForm.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdResignationForm.Name = "GrdResignationForm";
            this.GrdResignationForm.RowHeadersWidth = 70;
            this.GrdResignationForm.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdResignationForm.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdResignationForm.Size = new System.Drawing.Size(548, 282);
            this.GrdResignationForm.TabIndex = 0;
            this.GrdResignationForm.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdResignationForm_CellContentClick);
            this.GrdResignationForm.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdResignationForm_RowsAdded);
            this.GrdResignationForm.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdResignationForm_RowsRemoved);
            // 
            // ResignationNo
            // 
            this.ResignationNo.HeaderText = "Resignation No";
            this.ResignationNo.Name = "ResignationNo";
            this.ResignationNo.ReadOnly = true;
            this.ResignationNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ResignationNo.Width = 200;
            // 
            // ResignationDate
            // 
            this.ResignationDate.HeaderText = "Resignation Date";
            this.ResignationDate.Name = "ResignationDate";
            this.ResignationDate.ReadOnly = true;
            this.ResignationDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ResignationDate.Width = 150;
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
            // FrmResignationForm
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(747, 392);
            this.Controls.Add(this.TpResignationForm);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmResignationForm";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Resignation Form";
            this.Activated += new System.EventHandler(this.FrmResignationForm_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmResignationForm_FormClosing);
            this.Load += new System.EventHandler(this.FrmResignationForm_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmResignationForm_KeyPress);
            this.TpResignationForm.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdResignationForm)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TpResignationForm;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.RichTextBox richTxtDescription;
        private System.Windows.Forms.TextBox TxtSubject;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private System.Windows.Forms.Label LblResignationNo;
        private System.Windows.Forms.Label LblSubject;
        private System.Windows.Forms.Label LblEmployeeName;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private System.Windows.Forms.Label LblEmployeeCode;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.Label LblResignationDate;
        private System.Windows.Forms.TextBox TxtResignationNo;
        private System.Windows.Forms.TextBox TxtResignationDate;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.DateTimePicker DTP4;
        private System.Windows.Forms.DateTimePicker DTP3;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblSResignationNo;
        private System.Windows.Forms.TextBox TxtSResignationNo;
        private System.Windows.Forms.Button BtnShowAll;
        private DataGridViewEx GrdResignationForm;
        private System.Windows.Forms.DataGridViewTextBoxColumn ResignationNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn ResignationDate;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtDtOfRel;
        private System.Windows.Forms.DateTimePicker DTP1;
    }
}