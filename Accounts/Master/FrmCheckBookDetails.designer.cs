namespace SWOT_MFG
{
    partial class FrmCheckBookDetails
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCheckBookDetails));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TpOverTimeForm = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.BtnLoad = new System.Windows.Forms.Button();
            this.GrdflxCheck = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label4 = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.TxtDte = new System.Windows.Forms.TextBox();
            this.TxtEndNo = new System.Windows.Forms.TextBox();
            this.LblEndingNo = new System.Windows.Forms.Label();
            this.TxtStartingNo = new System.Windows.Forms.TextBox();
            this.LblStartNo = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.LblSlNo = new System.Windows.Forms.Label();
            this.LblBankName = new System.Windows.Forms.Label();
            this.TxtBankName = new System.Windows.Forms.TextBox();
            this.LblDt = new System.Windows.Forms.Label();
            this.TxtSlNo = new System.Windows.Forms.TextBox();
            this.TxtCode = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblSSlNo = new System.Windows.Forms.Label();
            this.TxtSSerielNo = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdChkBookDet = new SWOT_MFG.DataGridViewEx();
            this.SerielNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.OTFormNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Code = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.RequestDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.OTDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.HoursWorked = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.TxtCheckBookNo = new System.Windows.Forms.TextBox();
            this.LblCheckBookNo = new System.Windows.Forms.Label();
            this.TxtOTDate = new System.Windows.Forms.TextBox();
            this.LblDateofOT = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblDate = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TpOverTimeForm.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdflxCheck)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdChkBookDet)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // TpOverTimeForm
            // 
            this.TpOverTimeForm.Controls.Add(this.Add);
            this.TpOverTimeForm.Controls.Add(this.Edit);
            this.TpOverTimeForm.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TpOverTimeForm.Location = new System.Drawing.Point(-4, -4);
            this.TpOverTimeForm.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TpOverTimeForm.Name = "TpOverTimeForm";
            this.TpOverTimeForm.SelectedIndex = 0;
            this.TpOverTimeForm.Size = new System.Drawing.Size(928, 463);
            this.TpOverTimeForm.TabIndex = 0;
            this.TpOverTimeForm.SelectedIndexChanged += new System.EventHandler(this.TpResignationForm_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.BtnLoad);
            this.Add.Controls.Add(this.GrdflxCheck);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Controls.Add(this.DTP2);
            this.Add.Controls.Add(this.TxtDte);
            this.Add.Controls.Add(this.TxtEndNo);
            this.Add.Controls.Add(this.LblEndingNo);
            this.Add.Controls.Add(this.TxtStartingNo);
            this.Add.Controls.Add(this.LblStartNo);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.TxtAccountYear);
            this.Add.Controls.Add(this.LblSlNo);
            this.Add.Controls.Add(this.LblBankName);
            this.Add.Controls.Add(this.TxtBankName);
            this.Add.Controls.Add(this.LblDt);
            this.Add.Controls.Add(this.TxtSlNo);
            this.Add.Controls.Add(this.TxtCode);
            this.Add.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(920, 435);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // BtnLoad
            // 
            this.BtnLoad.BackColor = System.Drawing.Color.White;
            this.BtnLoad.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnLoad.BackgroundImage")));
            this.BtnLoad.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnLoad.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLoad.ForeColor = System.Drawing.Color.White;
            this.BtnLoad.Location = new System.Drawing.Point(437, 100);
            this.BtnLoad.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnLoad.Name = "BtnLoad";
            this.BtnLoad.Size = new System.Drawing.Size(100, 34);
            this.BtnLoad.TabIndex = 140;
            this.BtnLoad.Text = "Cheque &Load";
            this.BtnLoad.UseVisualStyleBackColor = false;
            this.BtnLoad.Click += new System.EventHandler(this.BtnLoad_Click);
            // 
            // GrdflxCheck
            // 
            this.GrdflxCheck.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdflxCheck.AutoResize = true;
            this.GrdflxCheck.ColumnInfo = resources.GetString("GrdflxCheck.ColumnInfo");
            this.GrdflxCheck.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F);
            this.GrdflxCheck.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdflxCheck.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdflxCheck.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdflxCheck.Location = new System.Drawing.Point(188, 156);
            this.GrdflxCheck.Name = "GrdflxCheck";
            this.GrdflxCheck.Rows.Count = 2;
            this.GrdflxCheck.Rows.DefaultSize = 21;
            this.GrdflxCheck.Size = new System.Drawing.Size(578, 196);
            this.GrdflxCheck.StyleInfo = resources.GetString("GrdflxCheck.StyleInfo");
            this.GrdflxCheck.TabIndex = 139;
            this.GrdflxCheck.Tag = "SOO";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(432, 49);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 138;
            this.label4.Text = "*";
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(448, 49);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(105, 15);
            this.LblHelp1.TabIndex = 137;
            this.LblHelp1.Text = "Press F1 For Help";
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(842, 17);
            this.DTP2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 21);
            this.DTP2.TabIndex = 134;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged_1);
            this.DTP2.Validated += new System.EventHandler(this.dateTimePicker1_Validated);
            // 
            // TxtDte
            // 
            this.TxtDte.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDte.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDte.Location = new System.Drawing.Point(769, 17);
            this.TxtDte.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDte.MaxLength = 100;
            this.TxtDte.Name = "TxtDte";
            this.TxtDte.Size = new System.Drawing.Size(73, 21);
            this.TxtDte.TabIndex = 2;
            this.TxtDte.Tag = "D Date";
            this.TxtDte.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDte_KeyPress);
            // 
            // TxtEndNo
            // 
            this.TxtEndNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEndNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEndNo.Location = new System.Drawing.Point(769, 73);
            this.TxtEndNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEndNo.MaxLength = 50;
            this.TxtEndNo.Name = "TxtEndNo";
            this.TxtEndNo.Size = new System.Drawing.Size(90, 21);
            this.TxtEndNo.TabIndex = 6;
            this.TxtEndNo.Tag = "N EndingNo ";
            this.TxtEndNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEndNo_KeyPress);
            this.TxtEndNo.Validated += new System.EventHandler(this.TxtEndNo_Validated);
            // 
            // LblEndingNo
            // 
            this.LblEndingNo.AutoSize = true;
            this.LblEndingNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEndingNo.Location = new System.Drawing.Point(695, 75);
            this.LblEndingNo.Name = "LblEndingNo";
            this.LblEndingNo.Size = new System.Drawing.Size(71, 15);
            this.LblEndingNo.TabIndex = 132;
            this.LblEndingNo.Text = "Ending No :";
            // 
            // TxtStartingNo
            // 
            this.TxtStartingNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtStartingNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtStartingNo.Location = new System.Drawing.Point(145, 73);
            this.TxtStartingNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtStartingNo.MaxLength = 50;
            this.TxtStartingNo.Name = "TxtStartingNo";
            this.TxtStartingNo.Size = new System.Drawing.Size(116, 21);
            this.TxtStartingNo.TabIndex = 5;
            this.TxtStartingNo.Tag = "N Starting No";
            this.TxtStartingNo.TextChanged += new System.EventHandler(this.TxtHoursWorked_TextChanged);
            this.TxtStartingNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtStartingNo_KeyPress);
            this.TxtStartingNo.Validated += new System.EventHandler(this.TxtStartingNo_Validated);
            // 
            // LblStartNo
            // 
            this.LblStartNo.AutoSize = true;
            this.LblStartNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblStartNo.Location = new System.Drawing.Point(68, 75);
            this.LblStartNo.Name = "LblStartNo";
            this.LblStartNo.Size = new System.Drawing.Size(74, 15);
            this.LblStartNo.TabIndex = 46;
            this.LblStartNo.Text = "Starting No :";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(786, 380);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 9;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(357, 380);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 7;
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
            this.BtnCancel.Location = new System.Drawing.Point(463, 380);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 8;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(201, 19);
            this.TxtAccountYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(109, 21);
            this.TxtAccountYear.TabIndex = 1;
            this.TxtAccountYear.Tag = "S Accyear";
            // 
            // LblSlNo
            // 
            this.LblSlNo.AutoSize = true;
            this.LblSlNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSlNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSlNo.Location = new System.Drawing.Point(99, 18);
            this.LblSlNo.Name = "LblSlNo";
            this.LblSlNo.Size = new System.Drawing.Size(43, 15);
            this.LblSlNo.TabIndex = 17;
            this.LblSlNo.Text = "Sl No :";
            // 
            // LblBankName
            // 
            this.LblBankName.AutoSize = true;
            this.LblBankName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblBankName.Location = new System.Drawing.Point(64, 47);
            this.LblBankName.Name = "LblBankName";
            this.LblBankName.Size = new System.Drawing.Size(78, 15);
            this.LblBankName.TabIndex = 14;
            this.LblBankName.Text = "Bank Name :";
            // 
            // TxtBankName
            // 
            this.TxtBankName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtBankName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBankName.Location = new System.Drawing.Point(211, 46);
            this.TxtBankName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtBankName.MaxLength = 100;
            this.TxtBankName.Name = "TxtBankName";
            this.TxtBankName.Size = new System.Drawing.Size(208, 21);
            this.TxtBankName.TabIndex = 4;
            this.TxtBankName.Tag = "";
            this.TxtBankName.DoubleClick += new System.EventHandler(this.TxtBankName_DoubleClick);
            this.TxtBankName.Enter += new System.EventHandler(this.TxtBankName_Enter);
            this.TxtBankName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtBankName_KeyDown);
            this.TxtBankName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtBankName_KeyPress);
            this.TxtBankName.Leave += new System.EventHandler(this.TxtBankName_Leave);
            // 
            // LblDt
            // 
            this.LblDt.AutoSize = true;
            this.LblDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDt.Location = new System.Drawing.Point(724, 18);
            this.LblDt.Name = "LblDt";
            this.LblDt.Size = new System.Drawing.Size(42, 15);
            this.LblDt.TabIndex = 18;
            this.LblDt.Text = " Date :";
            // 
            // TxtSlNo
            // 
            this.TxtSlNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSlNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSlNo.Location = new System.Drawing.Point(145, 19);
            this.TxtSlNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSlNo.MaxLength = 50;
            this.TxtSlNo.Name = "TxtSlNo";
            this.TxtSlNo.ReadOnly = true;
            this.TxtSlNo.Size = new System.Drawing.Size(57, 21);
            this.TxtSlNo.TabIndex = 0;
            this.TxtSlNo.Tag = "S Seriel No";
            // 
            // TxtCode
            // 
            this.TxtCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCode.Location = new System.Drawing.Point(145, 46);
            this.TxtCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCode.MaxLength = 50;
            this.TxtCode.Name = "TxtCode";
            this.TxtCode.Size = new System.Drawing.Size(67, 21);
            this.TxtCode.TabIndex = 3;
            this.TxtCode.Tag = "S Bank";
            this.TxtCode.DoubleClick += new System.EventHandler(this.TxtCode_DoubleClick);
            this.TxtCode.Enter += new System.EventHandler(this.TxtCode_Enter);
            this.TxtCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCode_KeyDown);
            this.TxtCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCode_KeyPress);
            this.TxtCode.Leave += new System.EventHandler(this.TxtCode_Leave);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.LblHelp);
            this.Edit.Controls.Add(this.LblSSlNo);
            this.Edit.Controls.Add(this.TxtSSerielNo);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.GrdChkBookDet);
            this.Edit.Controls.Add(this.TxtTo);
            this.Edit.Controls.Add(this.LblTo);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(920, 435);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(312, 19);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 38;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblSSlNo
            // 
            this.LblSSlNo.AutoSize = true;
            this.LblSSlNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSSlNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSSlNo.Location = new System.Drawing.Point(83, 19);
            this.LblSSlNo.Name = "LblSSlNo";
            this.LblSSlNo.Size = new System.Drawing.Size(64, 15);
            this.LblSSlNo.TabIndex = 37;
            this.LblSSlNo.Text = "Serial No :";
            // 
            // TxtSSerielNo
            // 
            this.TxtSSerielNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSSerielNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSSerielNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSSerielNo.Location = new System.Drawing.Point(150, 17);
            this.TxtSSerielNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSSerielNo.MaxLength = 50;
            this.TxtSSerielNo.Name = "TxtSSerielNo";
            this.TxtSSerielNo.Size = new System.Drawing.Size(156, 21);
            this.TxtSSerielNo.TabIndex = 36;
            this.TxtSSerielNo.Tag = "";
            this.TxtSSerielNo.TextChanged += new System.EventHandler(this.TxtSResignationNo_TextChanged);
            this.TxtSSerielNo.DoubleClick += new System.EventHandler(this.TxtSSerielNo_DoubleClick);
            this.TxtSSerielNo.Enter += new System.EventHandler(this.TxtSResignationNo_Enter);
            this.TxtSSerielNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSResignationNo_KeyDown);
            this.TxtSSerielNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSResignationNo_KeyPress);
            this.TxtSSerielNo.Leave += new System.EventHandler(this.TxtSResignationNo_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(764, 14);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 3;
            this.BtnShowAll.Text = "Sho&w All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdChkBookDet
            // 
            this.GrdChkBookDet.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdChkBookDet.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdChkBookDet.ColumnHeadersHeight = 40;
            this.GrdChkBookDet.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdChkBookDet.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.SerielNo,
            this.Column1,
            this.OTFormNo,
            this.Code,
            this.RequestDate,
            this.OTDate,
            this.HoursWorked,
            this.GrdEdit,
            this.GrdDelete,
            this.Column2});
            this.GrdChkBookDet.GridColor = System.Drawing.Color.Black;
            this.GrdChkBookDet.Location = new System.Drawing.Point(32, 69);
            this.GrdChkBookDet.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdChkBookDet.Name = "GrdChkBookDet";
            this.GrdChkBookDet.RowHeadersWidth = 50;
            this.GrdChkBookDet.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdChkBookDet.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdChkBookDet.Size = new System.Drawing.Size(852, 326);
            this.GrdChkBookDet.TabIndex = 0;
            this.GrdChkBookDet.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdCheckBookDetails_CellContentClick);
            this.GrdChkBookDet.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdResignationForm_RowsRemoved);
            // 
            // SerielNo
            // 
            this.SerielNo.DataPropertyName = "SerielNo";
            this.SerielNo.HeaderText = "SerielNo";
            this.SerielNo.Name = "SerielNo";
            this.SerielNo.Width = 80;
            // 
            // Column1
            // 
            this.Column1.DataPropertyName = "Date";
            this.Column1.HeaderText = "Date";
            this.Column1.Name = "Column1";
            // 
            // OTFormNo
            // 
            this.OTFormNo.DataPropertyName = "BankName";
            this.OTFormNo.HeaderText = "Bank Name";
            this.OTFormNo.Name = "OTFormNo";
            this.OTFormNo.ReadOnly = true;
            this.OTFormNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.OTFormNo.Width = 140;
            // 
            // Code
            // 
            this.Code.DataPropertyName = "Code";
            this.Code.HeaderText = "Code";
            this.Code.Name = "Code";
            // 
            // RequestDate
            // 
            this.RequestDate.DataPropertyName = "CheckBookNo";
            this.RequestDate.HeaderText = "Check Book No";
            this.RequestDate.Name = "RequestDate";
            this.RequestDate.ReadOnly = true;
            this.RequestDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.RequestDate.Visible = false;
            this.RequestDate.Width = 120;
            // 
            // OTDate
            // 
            this.OTDate.DataPropertyName = "StartingNo";
            this.OTDate.HeaderText = "Starting No";
            this.OTDate.Name = "OTDate";
            this.OTDate.ReadOnly = true;
            this.OTDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // HoursWorked
            // 
            this.HoursWorked.DataPropertyName = "EndingNo";
            this.HoursWorked.HeaderText = "Ending No";
            this.HoursWorked.Name = "HoursWorked";
            this.HoursWorked.ReadOnly = true;
            this.HoursWorked.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Width = 80;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Width = 80;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "IncNo";
            this.Column2.Name = "Column2";
            this.Column2.Visible = false;
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Location = new System.Drawing.Point(346, 293);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTo.MaxLength = 100;
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(89, 21);
            this.TxtTo.TabIndex = 43;
            this.TxtTo.Tag = "";
            this.TxtTo.Visible = false;
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(315, 297);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 41;
            this.LblTo.Text = "To :";
            this.LblTo.Visible = false;
            // 
            // TxtCheckBookNo
            // 
            this.TxtCheckBookNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCheckBookNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCheckBookNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCheckBookNo.Location = new System.Drawing.Point(32, 18);
            this.TxtCheckBookNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCheckBookNo.MaxLength = 50;
            this.TxtCheckBookNo.Name = "TxtCheckBookNo";
            this.TxtCheckBookNo.Size = new System.Drawing.Size(104, 21);
            this.TxtCheckBookNo.TabIndex = 3;
            this.TxtCheckBookNo.Tag = "";
            this.TxtCheckBookNo.Visible = false;
            this.TxtCheckBookNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCheckBookNo_KeyPress);
            // 
            // LblCheckBookNo
            // 
            this.LblCheckBookNo.AutoSize = true;
            this.LblCheckBookNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCheckBookNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCheckBookNo.Location = new System.Drawing.Point(29, 22);
            this.LblCheckBookNo.Name = "LblCheckBookNo";
            this.LblCheckBookNo.Size = new System.Drawing.Size(106, 15);
            this.LblCheckBookNo.TabIndex = 13;
            this.LblCheckBookNo.Text = "Cheque Book No :";
            this.LblCheckBookNo.Visible = false;
            // 
            // TxtOTDate
            // 
            this.TxtOTDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtOTDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOTDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOTDate.Location = new System.Drawing.Point(22, 19);
            this.TxtOTDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtOTDate.MaxLength = 50;
            this.TxtOTDate.Name = "TxtOTDate";
            this.TxtOTDate.Size = new System.Drawing.Size(89, 21);
            this.TxtOTDate.TabIndex = 5;
            this.TxtOTDate.Tag = "";
            this.TxtOTDate.Visible = false;
            this.TxtOTDate.Enter += new System.EventHandler(this.TxtOTDate_Enter);
            this.TxtOTDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtOTDate_KeyPress);
            this.TxtOTDate.Leave += new System.EventHandler(this.TxtOTDate_Leave);
            // 
            // LblDateofOT
            // 
            this.LblDateofOT.AutoSize = true;
            this.LblDateofOT.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDateofOT.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblDateofOT.Location = new System.Drawing.Point(29, 18);
            this.LblDateofOT.Name = "LblDateofOT";
            this.LblDateofOT.Size = new System.Drawing.Size(58, 15);
            this.LblDateofOT.TabIndex = 44;
            this.LblDateofOT.Text = "OT Date :";
            this.LblDateofOT.Visible = false;
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(58, 12);
            this.DTP1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 6;
            this.DTP1.Visible = false;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(87, 20);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 48;
            this.LblS1.Text = "*";
            this.LblS1.Visible = false;
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(44, 18);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(77, 15);
            this.LblDate.TabIndex = 50;
            this.LblDate.Text = "(dd/MM/yyyy)";
            this.LblDate.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(57, 17);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(42, 15);
            this.label2.TabIndex = 136;
            this.label2.Text = "Code :";
            this.label2.Visible = false;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TxtOTDate);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtCheckBookNo);
            this.groupBox1.Controls.Add(this.LblCheckBookNo);
            this.groupBox1.Controls.Add(this.LblDateofOT);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.LblS1);
            this.groupBox1.Controls.Add(this.LblDate);
            this.groupBox1.Location = new System.Drawing.Point(26, 410);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(11, 10);
            this.groupBox1.TabIndex = 141;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "groupBox1";
            // 
            // FrmCheckBookDetails
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(922, 470);
            this.Controls.Add(this.TpOverTimeForm);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCheckBookDetails";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Cheque Book ";
            this.Activated += new System.EventHandler(this.FrmCheckBookDetails_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmOverTimeRequest_FormClosing);
            this.Load += new System.EventHandler(this.FrmOverTimeRequest_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmOverTimeRequest_KeyPress);
            this.TpOverTimeForm.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdflxCheck)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdChkBookDet)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TpOverTimeForm;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private System.Windows.Forms.Label LblSlNo;
        private System.Windows.Forms.Label LblBankName;
        private System.Windows.Forms.TextBox TxtBankName;
        private System.Windows.Forms.Label LblDt;
        private System.Windows.Forms.TextBox TxtSlNo;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblSSlNo;
        private System.Windows.Forms.TextBox TxtSSerielNo;
        private System.Windows.Forms.Button BtnShowAll;
        private DataGridViewEx GrdChkBookDet;
        private System.Windows.Forms.Label LblStartNo;
        private System.Windows.Forms.TextBox TxtStartingNo;
        private System.Windows.Forms.TextBox TxtEndNo;
        private System.Windows.Forms.Label LblEndingNo;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.TextBox TxtCode;
        private System.Windows.Forms.TextBox TxtDte;
        private System.Windows.Forms.Button BtnLoad;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdflxCheck;
        private System.Windows.Forms.TextBox TxtCheckBookNo;
        private System.Windows.Forms.Label LblCheckBookNo;
        private System.Windows.Forms.TextBox TxtOTDate;
        private System.Windows.Forms.Label LblDateofOT;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.DataGridViewTextBoxColumn SerielNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn OTFormNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn Code;
        private System.Windows.Forms.DataGridViewTextBoxColumn RequestDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn OTDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn HoursWorked;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
    }
}