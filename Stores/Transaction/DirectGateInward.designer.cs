namespace SWOT_MFG
{
    partial class DirectGateInward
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(DirectGateInward));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TblGateInward = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.ICRNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.ICRDate = new System.Windows.Forms.TextBox();
            this.LblHp2 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtRemarks = new System.Windows.Forms.TextBox();
            this.LblPurchaseBy = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.TxtPurchaseByName = new System.Windows.Forms.TextBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblRemarks = new System.Windows.Forms.Label();
            this.TxtVendorName = new System.Windows.Forms.TextBox();
            this.LblCusCode = new System.Windows.Forms.Label();
            this.TxtVendorCode = new System.Windows.Forms.TextBox();
            this.LblInwardDate = new System.Windows.Forms.Label();
            this.TxtBillNo = new System.Windows.Forms.TextBox();
            this.LbVendorType = new System.Windows.Forms.Label();
            this.LblInwardNo = new System.Windows.Forms.Label();
            this.CmbVendorType = new System.Windows.Forms.ComboBox();
            this.TxtBillDate = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.LblLocation = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdSJournal = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewTextBoxColumn9 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn10 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewImageColumn3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn4 = new System.Windows.Forms.DataGridViewImageColumn();
            this.button1 = new System.Windows.Forms.Button();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.txtSBillNo = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdGateInward = new SWOT_MFG.DataGridViewEx();
            this.InwardNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.InwardDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EditColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.DeleteColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.TblGateInward.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSJournal)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGateInward)).BeginInit();
            this.SuspendLayout();
            // 
            // TblGateInward
            // 
            this.TblGateInward.Controls.Add(this.Add);
            this.TblGateInward.Controls.Add(this.Edit);
            this.TblGateInward.Location = new System.Drawing.Point(2, 1);
            this.TblGateInward.Name = "TblGateInward";
            this.TblGateInward.SelectedIndex = 0;
            this.TblGateInward.Size = new System.Drawing.Size(876, 264);
            this.TblGateInward.TabIndex = 1;
            this.TblGateInward.SelectedIndexChanged += new System.EventHandler(this.TblGateInward_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(868, 238);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.dateTimePicker2);
            this.groupBox1.Controls.Add(this.dateTimePicker1);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.ICRNo);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.ICRDate);
            this.groupBox1.Controls.Add(this.LblHp2);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.TxtRemarks);
            this.groupBox1.Controls.Add(this.LblPurchaseBy);
            this.groupBox1.Controls.Add(this.LblMandatory);
            this.groupBox1.Controls.Add(this.TxtPurchaseByName);
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.LblRemarks);
            this.groupBox1.Controls.Add(this.TxtVendorName);
            this.groupBox1.Controls.Add(this.LblCusCode);
            this.groupBox1.Controls.Add(this.TxtVendorCode);
            this.groupBox1.Controls.Add(this.LblInwardDate);
            this.groupBox1.Controls.Add(this.TxtBillNo);
            this.groupBox1.Controls.Add(this.LbVendorType);
            this.groupBox1.Controls.Add(this.LblInwardNo);
            this.groupBox1.Controls.Add(this.CmbVendorType);
            this.groupBox1.Controls.Add(this.TxtBillDate);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.LblLocation);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Location = new System.Drawing.Point(6, 6);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(860, 229);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(738, 77);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(20, 20);
            this.dateTimePicker2.TabIndex = 227;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(738, 48);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(20, 20);
            this.dateTimePicker1.TabIndex = 226;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(574, 79);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(62, 15);
            this.label2.TabIndex = 225;
            this.label2.Text = "ICR Date :";
            // 
            // ICRNo
            // 
            this.ICRNo.BackColor = System.Drawing.Color.White;
            this.ICRNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.ICRNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ICRNo.Location = new System.Drawing.Point(108, 75);
            this.ICRNo.MaxLength = 25;
            this.ICRNo.Name = "ICRNo";
            this.ICRNo.Size = new System.Drawing.Size(234, 20);
            this.ICRNo.TabIndex = 222;
            this.ICRNo.Tag = "S Bill No";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(56, 77);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(52, 15);
            this.label3.TabIndex = 224;
            this.label3.Text = "ICR No :";
            // 
            // ICRDate
            // 
            this.ICRDate.AcceptsReturn = true;
            this.ICRDate.BackColor = System.Drawing.Color.LightGray;
            this.ICRDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.ICRDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.ICRDate.Enabled = false;
            this.ICRDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ICRDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.ICRDate.Location = new System.Drawing.Point(636, 77);
            this.ICRDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.ICRDate.MaximumSize = new System.Drawing.Size(110, 22);
            this.ICRDate.MaxLength = 100;
            this.ICRDate.Name = "ICRDate";
            this.ICRDate.ReadOnly = true;
            this.ICRDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.ICRDate.Size = new System.Drawing.Size(103, 20);
            this.ICRDate.TabIndex = 223;
            this.ICRDate.Tag = "D IPR Date";
            // 
            // LblHp2
            // 
            this.LblHp2.AutoSize = true;
            this.LblHp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp2.ForeColor = System.Drawing.Color.Blue;
            this.LblHp2.Location = new System.Drawing.Point(389, 107);
            this.LblHp2.Name = "LblHp2";
            this.LblHp2.Size = new System.Drawing.Size(105, 15);
            this.LblHp2.TabIndex = 221;
            this.LblHp2.Text = "Press F1 For Help";
            this.LblHp2.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(380, 105);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 220;
            this.label4.Text = "*";
            // 
            // TxtRemarks
            // 
            this.TxtRemarks.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRemarks.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRemarks.Location = new System.Drawing.Point(108, 138);
            this.TxtRemarks.Multiline = true;
            this.TxtRemarks.Name = "TxtRemarks";
            this.TxtRemarks.Size = new System.Drawing.Size(668, 39);
            this.TxtRemarks.TabIndex = 215;
            // 
            // LblPurchaseBy
            // 
            this.LblPurchaseBy.AutoSize = true;
            this.LblPurchaseBy.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPurchaseBy.Location = new System.Drawing.Point(552, 107);
            this.LblPurchaseBy.Name = "LblPurchaseBy";
            this.LblPurchaseBy.Size = new System.Drawing.Size(81, 15);
            this.LblPurchaseBy.TabIndex = 219;
            this.LblPurchaseBy.Text = "Purchase By :";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(735, 207);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 211;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // TxtPurchaseByName
            // 
            this.TxtPurchaseByName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPurchaseByName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPurchaseByName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPurchaseByName.Location = new System.Drawing.Point(636, 105);
            this.TxtPurchaseByName.MaxLength = 25;
            this.TxtPurchaseByName.Name = "TxtPurchaseByName";
            this.TxtPurchaseByName.Size = new System.Drawing.Size(177, 21);
            this.TxtPurchaseByName.TabIndex = 216;
            this.TxtPurchaseByName.Tag = "";
            this.TxtPurchaseByName.DoubleClick += new System.EventHandler(this.TxtPurchaseByName_DoubleClick);
            this.TxtPurchaseByName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPurchaseByName_KeyDown);
            this.TxtPurchaseByName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPurchaseByName_KeyPress);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(429, 189);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 214;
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
            this.BtnSubmit.Location = new System.Drawing.Point(323, 189);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 213;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblRemarks
            // 
            this.LblRemarks.AutoSize = true;
            this.LblRemarks.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRemarks.Location = new System.Drawing.Point(42, 143);
            this.LblRemarks.Name = "LblRemarks";
            this.LblRemarks.Size = new System.Drawing.Size(63, 15);
            this.LblRemarks.TabIndex = 217;
            this.LblRemarks.Text = "Remarks :";
            // 
            // TxtVendorName
            // 
            this.TxtVendorName.BackColor = System.Drawing.Color.LightGray;
            this.TxtVendorName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVendorName.Enabled = false;
            this.TxtVendorName.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVendorName.Location = new System.Drawing.Point(218, 104);
            this.TxtVendorName.MaxLength = 25;
            this.TxtVendorName.Name = "TxtVendorName";
            this.TxtVendorName.Size = new System.Drawing.Size(159, 20);
            this.TxtVendorName.TabIndex = 199;
            this.TxtVendorName.Tag = "";
            // 
            // LblCusCode
            // 
            this.LblCusCode.AutoSize = true;
            this.LblCusCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCusCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCusCode.Location = new System.Drawing.Point(7, 105);
            this.LblCusCode.Name = "LblCusCode";
            this.LblCusCode.Size = new System.Drawing.Size(98, 15);
            this.LblCusCode.TabIndex = 204;
            this.LblCusCode.Text = "Customer Code :";
            // 
            // TxtVendorCode
            // 
            this.TxtVendorCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtVendorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVendorCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVendorCode.Location = new System.Drawing.Point(108, 103);
            this.TxtVendorCode.MaxLength = 500;
            this.TxtVendorCode.Name = "TxtVendorCode";
            this.TxtVendorCode.Size = new System.Drawing.Size(110, 21);
            this.TxtVendorCode.TabIndex = 197;
            this.TxtVendorCode.Tag = "";
            this.TxtVendorCode.DoubleClick += new System.EventHandler(this.TxtVendorCode_DoubleClick);
            this.TxtVendorCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtVendorCode_KeyDown);
            this.TxtVendorCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtVendorCode_KeyPress);
            // 
            // LblInwardDate
            // 
            this.LblInwardDate.AutoSize = true;
            this.LblInwardDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInwardDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblInwardDate.Location = new System.Drawing.Point(574, 50);
            this.LblInwardDate.Name = "LblInwardDate";
            this.LblInwardDate.Size = new System.Drawing.Size(59, 15);
            this.LblInwardDate.TabIndex = 200;
            this.LblInwardDate.Text = "Bill Date :";
            // 
            // TxtBillNo
            // 
            this.TxtBillNo.BackColor = System.Drawing.Color.White;
            this.TxtBillNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtBillNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBillNo.Location = new System.Drawing.Point(108, 46);
            this.TxtBillNo.MaxLength = 25;
            this.TxtBillNo.Name = "TxtBillNo";
            this.TxtBillNo.Size = new System.Drawing.Size(234, 20);
            this.TxtBillNo.TabIndex = 195;
            this.TxtBillNo.Tag = "S Bill No";
            // 
            // LbVendorType
            // 
            this.LbVendorType.AutoSize = true;
            this.LbVendorType.BackColor = System.Drawing.Color.Transparent;
            this.LbVendorType.Cursor = System.Windows.Forms.Cursors.Default;
            this.LbVendorType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LbVendorType.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LbVendorType.Location = new System.Drawing.Point(549, 19);
            this.LbVendorType.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LbVendorType.Name = "LbVendorType";
            this.LbVendorType.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LbVendorType.Size = new System.Drawing.Size(84, 15);
            this.LbVendorType.TabIndex = 201;
            this.LbVendorType.Text = "Vendor Type  :";
            // 
            // LblInwardNo
            // 
            this.LblInwardNo.AutoSize = true;
            this.LblInwardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInwardNo.Location = new System.Drawing.Point(56, 48);
            this.LblInwardNo.Name = "LblInwardNo";
            this.LblInwardNo.Size = new System.Drawing.Size(49, 15);
            this.LblInwardNo.TabIndex = 198;
            this.LblInwardNo.Text = "Bill No :";
            // 
            // CmbVendorType
            // 
            this.CmbVendorType.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbVendorType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbVendorType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbVendorType.FormattingEnabled = true;
            this.CmbVendorType.Items.AddRange(new object[] {
            "Supplier",
            "SubContractor",
            "Both",
            "Customer",
            "Sales Return",
            "Returnable GRN",
            "Petty Cash",
            "Service Po"});
            this.CmbVendorType.Location = new System.Drawing.Point(636, 17);
            this.CmbVendorType.Name = "CmbVendorType";
            this.CmbVendorType.Size = new System.Drawing.Size(140, 23);
            this.CmbVendorType.TabIndex = 194;
            this.CmbVendorType.Tag = "";
            // 
            // TxtBillDate
            // 
            this.TxtBillDate.AcceptsReturn = true;
            this.TxtBillDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtBillDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtBillDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtBillDate.Enabled = false;
            this.TxtBillDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBillDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtBillDate.Location = new System.Drawing.Point(636, 48);
            this.TxtBillDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtBillDate.MaximumSize = new System.Drawing.Size(110, 22);
            this.TxtBillDate.MaxLength = 100;
            this.TxtBillDate.Name = "TxtBillDate";
            this.TxtBillDate.ReadOnly = true;
            this.TxtBillDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtBillDate.Size = new System.Drawing.Size(103, 20);
            this.TxtBillDate.TabIndex = 196;
            this.TxtBillDate.Tag = "D Bill Date";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(218, 15);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(159, 20);
            this.TxtLocationName.TabIndex = 6;
            // 
            // LblLocation
            // 
            this.LblLocation.AutoSize = true;
            this.LblLocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocation.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblLocation.Location = new System.Drawing.Point(45, 17);
            this.LblLocation.Name = "LblLocation";
            this.LblLocation.Size = new System.Drawing.Size(60, 15);
            this.LblLocation.TabIndex = 7;
            this.LblLocation.Text = "Location :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(108, 15);
            this.TxtLocationCode.MaxLength = 500;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(110, 21);
            this.TxtLocationCode.TabIndex = 5;
            this.TxtLocationCode.Tag = "S Location Code";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick_1);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown_1);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress_1);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.GrdSJournal);
            this.Edit.Controls.Add(this.button1);
            this.Edit.Controls.Add(this.textBox1);
            this.Edit.Controls.Add(this.label5);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(868, 238);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // GrdSJournal
            // 
            this.GrdSJournal.BackgroundColor = System.Drawing.Color.White;
            this.GrdSJournal.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSJournal.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdSJournal.ColumnHeadersHeight = 40;
            this.GrdSJournal.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSJournal.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn9,
            this.dataGridViewTextBoxColumn10,
            this.dataGridViewImageColumn3,
            this.dataGridViewImageColumn4});
            this.GrdSJournal.GridColor = System.Drawing.Color.Black;
            this.GrdSJournal.Location = new System.Drawing.Point(89, 44);
            this.GrdSJournal.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdSJournal.Name = "GrdSJournal";
            this.GrdSJournal.RowHeadersWidth = 70;
            this.GrdSJournal.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSJournal.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSJournal.Size = new System.Drawing.Size(607, 187);
            this.GrdSJournal.TabIndex = 5;
            this.GrdSJournal.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSJournal_CellContentClick);
            // 
            // dataGridViewTextBoxColumn9
            // 
            this.dataGridViewTextBoxColumn9.HeaderText = "Bill No";
            this.dataGridViewTextBoxColumn9.Name = "dataGridViewTextBoxColumn9";
            this.dataGridViewTextBoxColumn9.ReadOnly = true;
            this.dataGridViewTextBoxColumn9.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn9.Width = 200;
            // 
            // dataGridViewTextBoxColumn10
            // 
            this.dataGridViewTextBoxColumn10.HeaderText = "Bill Date";
            this.dataGridViewTextBoxColumn10.Name = "dataGridViewTextBoxColumn10";
            this.dataGridViewTextBoxColumn10.ReadOnly = true;
            this.dataGridViewTextBoxColumn10.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn10.Width = 150;
            // 
            // dataGridViewImageColumn3
            // 
            this.dataGridViewImageColumn3.HeaderText = "Edit";
            this.dataGridViewImageColumn3.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn3.Image")));
            this.dataGridViewImageColumn3.Name = "dataGridViewImageColumn3";
            this.dataGridViewImageColumn3.Width = 75;
            // 
            // dataGridViewImageColumn4
            // 
            this.dataGridViewImageColumn4.HeaderText = "Delete";
            this.dataGridViewImageColumn4.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn4.Image")));
            this.dataGridViewImageColumn4.Name = "dataGridViewImageColumn4";
            this.dataGridViewImageColumn4.Width = 75;
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(478, 6);
            this.button1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(100, 34);
            this.button1.TabIndex = 4;
            this.button1.Text = "Sho&w All";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // textBox1
            // 
            this.textBox1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.textBox1.Location = new System.Drawing.Point(139, 12);
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(223, 20);
            this.textBox1.TabIndex = 1;
            this.textBox1.TextChanged += new System.EventHandler(this.textBox1_TextChanged);
            this.textBox1.DoubleClick += new System.EventHandler(this.textBox1_DoubleClick);
            this.textBox1.KeyDown += new System.Windows.Forms.KeyEventHandler(this.textBox1_KeyDown);
            this.textBox1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox1_KeyPress);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(95, 15);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(43, 13);
            this.label5.TabIndex = 0;
            this.label5.Text = "Bill No :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(162, 14);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(49, 15);
            this.label1.TabIndex = 9;
            this.label1.Text = "Bill No :";
            // 
            // txtSBillNo
            // 
            this.txtSBillNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSBillNo.Location = new System.Drawing.Point(213, 13);
            this.txtSBillNo.Name = "txtSBillNo";
            this.txtSBillNo.Size = new System.Drawing.Size(283, 20);
            this.txtSBillNo.TabIndex = 8;
            this.txtSBillNo.TextChanged += new System.EventHandler(this.txtSBillNo_TextChanged);
            this.txtSBillNo.DoubleClick += new System.EventHandler(this.txtSBillNo_DoubleClick);
            this.txtSBillNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtSBillNo_KeyDown);
            this.txtSBillNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtSBillNo_KeyPress);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(568, 8);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 10;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.DataPropertyName = "EditColumn1";
            this.dataGridViewImageColumn1.FillWeight = 44.44698F;
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.ReadOnly = true;
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.ToolTipText = "Edit";
            this.dataGridViewImageColumn1.Width = 70;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.DataPropertyName = "DeleteColumn1";
            this.dataGridViewImageColumn2.FillWeight = 57.27144F;
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.ReadOnly = true;
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.ToolTipText = "Delete";
            this.dataGridViewImageColumn2.Width = 70;
            // 
            // GrdGateInward
            // 
            this.GrdGateInward.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdGateInward.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdGateInward.ColumnHeadersHeight = 40;
            this.GrdGateInward.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdGateInward.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.InwardNo,
            this.InwardDate,
            this.EditColumn1,
            this.DeleteColumn1});
            this.GrdGateInward.GridColor = System.Drawing.Color.Black;
            this.GrdGateInward.Location = new System.Drawing.Point(77, 48);
            this.GrdGateInward.Name = "GrdGateInward";
            this.GrdGateInward.RowHeadersWidth = 70;
            this.GrdGateInward.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdGateInward.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdGateInward.Size = new System.Drawing.Size(646, 154);
            this.GrdGateInward.TabIndex = 7;
            this.GrdGateInward.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdGateInward_CellContentClick);
            // 
            // InwardNo
            // 
            this.InwardNo.DataPropertyName = "BillNo";
            this.InwardNo.FillWeight = 118.3432F;
            this.InwardNo.HeaderText = "Bill No";
            this.InwardNo.Name = "InwardNo";
            this.InwardNo.ReadOnly = true;
            this.InwardNo.Width = 200;
            // 
            // InwardDate
            // 
            this.InwardDate.DataPropertyName = "BillDate";
            this.InwardDate.FillWeight = 179.9384F;
            this.InwardDate.HeaderText = "Bill Date";
            this.InwardDate.Name = "InwardDate";
            this.InwardDate.ReadOnly = true;
            this.InwardDate.Width = 150;
            // 
            // EditColumn1
            // 
            this.EditColumn1.DataPropertyName = "EditColumn1";
            this.EditColumn1.FillWeight = 44.44698F;
            this.EditColumn1.HeaderText = "Edit";
            this.EditColumn1.Image = ((System.Drawing.Image)(resources.GetObject("EditColumn1.Image")));
            this.EditColumn1.Name = "EditColumn1";
            this.EditColumn1.ReadOnly = true;
            this.EditColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.EditColumn1.ToolTipText = "Edit";
            // 
            // DeleteColumn1
            // 
            this.DeleteColumn1.DataPropertyName = "DeleteColumn1";
            this.DeleteColumn1.FillWeight = 57.27144F;
            this.DeleteColumn1.HeaderText = "Delete";
            this.DeleteColumn1.Image = ((System.Drawing.Image)(resources.GetObject("DeleteColumn1.Image")));
            this.DeleteColumn1.Name = "DeleteColumn1";
            this.DeleteColumn1.ReadOnly = true;
            this.DeleteColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.DeleteColumn1.ToolTipText = "Delete";
            // 
            // DirectGateInward
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(879, 265);
            this.Controls.Add(this.TblGateInward);
            this.Name = "DirectGateInward";
            this.Text = "Direct Gate Inward";
            this.Load += new System.EventHandler(this.DirectGateInward_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.DirectGateInward_KeyPress);
            this.TblGateInward.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSJournal)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGateInward)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TblGateInward;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label LblLocation;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.TextBox TxtVendorName;
        private System.Windows.Forms.Label LblCusCode;
        private System.Windows.Forms.TextBox TxtVendorCode;
        private System.Windows.Forms.Label LblInwardDate;
        private System.Windows.Forms.TextBox TxtBillNo;
        public System.Windows.Forms.Label LbVendorType;
        private System.Windows.Forms.Label LblInwardNo;
        private System.Windows.Forms.ComboBox CmbVendorType;
        public System.Windows.Forms.TextBox TxtBillDate;
        private System.Windows.Forms.TextBox TxtRemarks;
        private System.Windows.Forms.Label LblPurchaseBy;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.TextBox TxtPurchaseByName;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblRemarks;
        private System.Windows.Forms.Label LblHp2;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox txtSBillNo;
        private DataGridViewEx GrdGateInward;
        private System.Windows.Forms.DataGridViewTextBoxColumn InwardNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn InwardDate;
        private System.Windows.Forms.DataGridViewImageColumn EditColumn1;
        private System.Windows.Forms.DataGridViewImageColumn DeleteColumn1;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox ICRNo;
        private System.Windows.Forms.Label label3;
        public System.Windows.Forms.TextBox ICRDate;
        private System.Windows.Forms.TextBox textBox1;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Button button1;
        private DataGridViewEx GrdSJournal;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn9;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn10;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn3;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn4;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
    }
}