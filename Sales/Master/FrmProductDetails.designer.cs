namespace SWOT_MFG
{
    partial class FrmProductDetails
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProductDetails));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TxtCategory = new System.Windows.Forms.TextBox();
            this.TxtGroup = new System.Windows.Forms.TextBox();
            this.lblUom = new System.Windows.Forms.Label();
            this.LblGroup = new System.Windows.Forms.Label();
            this.LblCategory = new System.Windows.Forms.Label();
            this.TxtUom = new System.Windows.Forms.TextBox();
            this.lbls1 = new System.Windows.Forms.Label();
            this.lblhelp = new System.Windows.Forms.Label();
            this.lblmantory = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.txtRevDate = new System.Windows.Forms.TextBox();
            this.txtRevNo = new System.Windows.Forms.TextBox();
            this.TxtReason = new System.Windows.Forms.TextBox();
            this.LblReason = new System.Windows.Forms.Label();
            this.chkRev = new System.Windows.Forms.CheckBox();
            this.label3 = new System.Windows.Forms.Label();
            this.lblHp2 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.LblHp3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.lblOrdQty = new System.Windows.Forms.Label();
            this.TxtOrdQty = new System.Windows.Forms.TextBox();
            this.LblReQty = new System.Windows.Forms.Label();
            this.TxtReQty = new System.Windows.Forms.TextBox();
            this.LblMaxQty = new System.Windows.Forms.Label();
            this.TxtMaxQty = new System.Windows.Forms.TextBox();
            this.LblMinQty = new System.Windows.Forms.Label();
            this.TxtMinQty = new System.Windows.Forms.TextBox();
            this.LblCost = new System.Windows.Forms.Label();
            this.TxtCost = new System.Windows.Forms.TextBox();
            this.TxtProductName = new System.Windows.Forms.TextBox();
            this.Txtproductcode = new System.Windows.Forms.TextBox();
            this.Lblproductcode = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.LblProductName = new System.Windows.Forms.Label();
            this.lbls2 = new System.Windows.Forms.Label();
            this.groupBox6 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TbCtrlSupplier = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.TbCtrlVender1 = new System.Windows.Forms.TabControl();
            this.ProductDetails = new System.Windows.Forms.TabPage();
            this.tabPage1 = new System.Windows.Forms.TabPage();
            this.CobTax = new System.Windows.Forms.ComboBox();
            this.LblTax = new System.Windows.Forms.Label();
            this.CobExDuty = new System.Windows.Forms.ComboBox();
            this.LblExDutys = new System.Windows.Forms.Label();
            this.LblTarNo = new System.Windows.Forms.Label();
            this.TxtTarNo = new System.Windows.Forms.TextBox();
            this.lblComName = new System.Windows.Forms.Label();
            this.TxtComName = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblEditF1 = new System.Windows.Forms.Label();
            this.TxtSCategory = new System.Windows.Forms.TextBox();
            this.LblSProduct = new System.Windows.Forms.Label();
            this.GridProduct = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column7 = new System.Windows.Forms.DataGridViewImageColumn();
            this.groupBox1.SuspendLayout();
            this.groupBox6.SuspendLayout();
            this.TbCtrlSupplier.SuspendLayout();
            this.Add.SuspendLayout();
            this.TbCtrlVender1.SuspendLayout();
            this.ProductDetails.SuspendLayout();
            this.tabPage1.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridProduct)).BeginInit();
            this.SuspendLayout();
            // 
            // TxtCategory
            // 
            this.TxtCategory.AcceptsReturn = true;
            this.TxtCategory.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCategory.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCategory.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCategory.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCategory.Location = new System.Drawing.Point(129, 36);
            this.TxtCategory.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtCategory.MaxLength = 100;
            this.TxtCategory.Name = "TxtCategory";
            this.TxtCategory.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCategory.Size = new System.Drawing.Size(149, 21);
            this.TxtCategory.TabIndex = 0;
            this.TxtCategory.Tag = "S Category";
            this.TxtCategory.TextChanged += new System.EventHandler(this.TxtCategory_TextChanged);
            this.TxtCategory.DoubleClick += new System.EventHandler(this.TxtCategory_DoubleClick);
            this.TxtCategory.Enter += new System.EventHandler(this.TxtCategory_Enter);
            this.TxtCategory.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCategory_KeyDown);
            this.TxtCategory.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCategory_KeyPress);
            this.TxtCategory.Leave += new System.EventHandler(this.TxtCategory_Leave);
            // 
            // TxtGroup
            // 
            this.TxtGroup.AcceptsReturn = true;
            this.TxtGroup.BackColor = System.Drawing.SystemColors.Window;
            this.TxtGroup.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGroup.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtGroup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGroup.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtGroup.Location = new System.Drawing.Point(559, 37);
            this.TxtGroup.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtGroup.MaxLength = 100;
            this.TxtGroup.Name = "TxtGroup";
            this.TxtGroup.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtGroup.Size = new System.Drawing.Size(151, 21);
            this.TxtGroup.TabIndex = 1;
            this.TxtGroup.Tag = "S Group";
            this.TxtGroup.TextChanged += new System.EventHandler(this.TxtGroup_TextChanged);
            this.TxtGroup.DoubleClick += new System.EventHandler(this.TxtGroup_DoubleClick);
            this.TxtGroup.Enter += new System.EventHandler(this.TxtGroup_Enter);
            this.TxtGroup.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtGroup_KeyDown);
            this.TxtGroup.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGroup_KeyPress);
            this.TxtGroup.Leave += new System.EventHandler(this.TxtGroup_Leave);
            // 
            // lblUom
            // 
            this.lblUom.AutoSize = true;
            this.lblUom.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.lblUom.Cursor = System.Windows.Forms.Cursors.Default;
            this.lblUom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblUom.ForeColor = System.Drawing.Color.Black;
            this.lblUom.Location = new System.Drawing.Point(82, 91);
            this.lblUom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblUom.Name = "lblUom";
            this.lblUom.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.lblUom.Size = new System.Drawing.Size(42, 15);
            this.lblUom.TabIndex = 5;
            this.lblUom.Text = "UOM :";
            // 
            // LblGroup
            // 
            this.LblGroup.AutoSize = true;
            this.LblGroup.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblGroup.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblGroup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGroup.ForeColor = System.Drawing.Color.Black;
            this.LblGroup.Location = new System.Drawing.Point(507, 40);
            this.LblGroup.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblGroup.Name = "LblGroup";
            this.LblGroup.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblGroup.Size = new System.Drawing.Size(47, 15);
            this.LblGroup.TabIndex = 3;
            this.LblGroup.Text = "Group :";
            // 
            // LblCategory
            // 
            this.LblCategory.AutoSize = true;
            this.LblCategory.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblCategory.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCategory.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCategory.Location = new System.Drawing.Point(63, 36);
            this.LblCategory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblCategory.Name = "LblCategory";
            this.LblCategory.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCategory.Size = new System.Drawing.Size(61, 15);
            this.LblCategory.TabIndex = 4;
            this.LblCategory.Text = "Category :";
            // 
            // TxtUom
            // 
            this.TxtUom.AcceptsReturn = true;
            this.TxtUom.BackColor = System.Drawing.Color.White;
            this.TxtUom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtUom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtUom.Location = new System.Drawing.Point(129, 88);
            this.TxtUom.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtUom.MaxLength = 100;
            this.TxtUom.Name = "TxtUom";
            this.TxtUom.Size = new System.Drawing.Size(149, 21);
            this.TxtUom.TabIndex = 4;
            this.TxtUom.Tag = "S Uom";
            this.TxtUom.DoubleClick += new System.EventHandler(this.TxtUom_DoubleClick);
            this.TxtUom.Enter += new System.EventHandler(this.TxtUom_Enter);
            this.TxtUom.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtUom_KeyDown);
            this.TxtUom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtUom_KeyPress);
            this.TxtUom.Leave += new System.EventHandler(this.TxtUom_Leave);
            // 
            // lbls1
            // 
            this.lbls1.AutoSize = true;
            this.lbls1.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            this.lbls1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls1.ForeColor = System.Drawing.Color.Blue;
            this.lbls1.Location = new System.Drawing.Point(172, 39);
            this.lbls1.Name = "lbls1";
            this.lbls1.Size = new System.Drawing.Size(14, 17);
            this.lbls1.TabIndex = 6;
            this.lbls1.Text = "*";
            // 
            // lblhelp
            // 
            this.lblhelp.AutoSize = true;
            this.lblhelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp.Location = new System.Drawing.Point(296, 38);
            this.lblhelp.Name = "lblhelp";
            this.lblhelp.Size = new System.Drawing.Size(105, 15);
            this.lblhelp.TabIndex = 7;
            this.lblhelp.Text = "Press F1 For Help";
            this.lblhelp.Visible = false;
            // 
            // lblmantory
            // 
            this.lblmantory.AutoSize = true;
            this.lblmantory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblmantory.ForeColor = System.Drawing.Color.Blue;
            this.lblmantory.Location = new System.Drawing.Point(709, 30);
            this.lblmantory.Name = "lblmantory";
            this.lblmantory.Size = new System.Drawing.Size(120, 16);
            this.lblmantory.TabIndex = 0;
            this.lblmantory.Text = "* Mandatory Fields";
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.groupBox1.Controls.Add(this.txtRevDate);
            this.groupBox1.Controls.Add(this.txtRevNo);
            this.groupBox1.Controls.Add(this.TxtReason);
            this.groupBox1.Controls.Add(this.LblReason);
            this.groupBox1.Controls.Add(this.chkRev);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.lblHp2);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.LblHp3);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.lblOrdQty);
            this.groupBox1.Controls.Add(this.TxtOrdQty);
            this.groupBox1.Controls.Add(this.LblReQty);
            this.groupBox1.Controls.Add(this.TxtReQty);
            this.groupBox1.Controls.Add(this.LblMaxQty);
            this.groupBox1.Controls.Add(this.TxtMaxQty);
            this.groupBox1.Controls.Add(this.LblMinQty);
            this.groupBox1.Controls.Add(this.TxtMinQty);
            this.groupBox1.Controls.Add(this.LblCost);
            this.groupBox1.Controls.Add(this.TxtCost);
            this.groupBox1.Controls.Add(this.TxtProductName);
            this.groupBox1.Controls.Add(this.Txtproductcode);
            this.groupBox1.Controls.Add(this.Lblproductcode);
            this.groupBox1.Controls.Add(this.LblS3);
            this.groupBox1.Controls.Add(this.LblProductName);
            this.groupBox1.Controls.Add(this.TxtGroup);
            this.groupBox1.Controls.Add(this.LblCategory);
            this.groupBox1.Controls.Add(this.LblGroup);
            this.groupBox1.Controls.Add(this.lblUom);
            this.groupBox1.Controls.Add(this.TxtCategory);
            this.groupBox1.Controls.Add(this.TxtUom);
            this.groupBox1.Controls.Add(this.lbls1);
            this.groupBox1.Controls.Add(this.lblhelp);
            this.groupBox1.Controls.Add(this.lbls2);
            this.groupBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox1.Location = new System.Drawing.Point(6, 5);
            this.groupBox1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.groupBox1.Size = new System.Drawing.Size(846, 275);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Item Details";
            // 
            // txtRevDate
            // 
            this.txtRevDate.AcceptsReturn = true;
            this.txtRevDate.BackColor = System.Drawing.SystemColors.Window;
            this.txtRevDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRevDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtRevDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRevDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtRevDate.Location = new System.Drawing.Point(403, 173);
            this.txtRevDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtRevDate.MaxLength = 100;
            this.txtRevDate.Name = "txtRevDate";
            this.txtRevDate.ReadOnly = true;
            this.txtRevDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtRevDate.Size = new System.Drawing.Size(88, 21);
            this.txtRevDate.TabIndex = 68;
            this.txtRevDate.Tag = "";
            this.txtRevDate.Visible = false;
            // 
            // txtRevNo
            // 
            this.txtRevNo.AcceptsReturn = true;
            this.txtRevNo.BackColor = System.Drawing.SystemColors.Window;
            this.txtRevNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRevNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtRevNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRevNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtRevNo.Location = new System.Drawing.Point(351, 173);
            this.txtRevNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtRevNo.MaxLength = 100;
            this.txtRevNo.Name = "txtRevNo";
            this.txtRevNo.ReadOnly = true;
            this.txtRevNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtRevNo.Size = new System.Drawing.Size(55, 21);
            this.txtRevNo.TabIndex = 67;
            this.txtRevNo.Tag = "";
            this.txtRevNo.Visible = false;
            // 
            // TxtReason
            // 
            this.TxtReason.AcceptsReturn = true;
            this.TxtReason.BackColor = System.Drawing.SystemColors.Window;
            this.TxtReason.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtReason.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtReason.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtReason.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtReason.Location = new System.Drawing.Point(125, 198);
            this.TxtReason.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtReason.MaxLength = 100;
            this.TxtReason.Multiline = true;
            this.TxtReason.Name = "TxtReason";
            this.TxtReason.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtReason.Size = new System.Drawing.Size(581, 67);
            this.TxtReason.TabIndex = 10;
            this.TxtReason.Tag = "S Reason";
            this.TxtReason.Visible = false;
            // 
            // LblReason
            // 
            this.LblReason.AutoSize = true;
            this.LblReason.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblReason.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblReason.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblReason.ForeColor = System.Drawing.Color.Black;
            this.LblReason.Location = new System.Drawing.Point(65, 201);
            this.LblReason.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblReason.Name = "LblReason";
            this.LblReason.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblReason.Size = new System.Drawing.Size(56, 15);
            this.LblReason.TabIndex = 64;
            this.LblReason.Text = "Reason :";
            this.LblReason.Visible = false;
            // 
            // chkRev
            // 
            this.chkRev.AutoSize = true;
            this.chkRev.Location = new System.Drawing.Point(268, 173);
            this.chkRev.Name = "chkRev";
            this.chkRev.Size = new System.Drawing.Size(76, 19);
            this.chkRev.TabIndex = 63;
            this.chkRev.Text = "Revision ";
            this.chkRev.UseVisualStyleBackColor = true;
            this.chkRev.CheckedChanged += new System.EventHandler(this.chkRev_CheckedChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(282, 65);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(13, 16);
            this.label3.TabIndex = 62;
            this.label3.Text = "*";
            // 
            // lblHp2
            // 
            this.lblHp2.AutoSize = true;
            this.lblHp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHp2.ForeColor = System.Drawing.Color.Blue;
            this.lblHp2.Location = new System.Drawing.Point(730, 38);
            this.lblHp2.Name = "lblHp2";
            this.lblHp2.Size = new System.Drawing.Size(105, 15);
            this.lblHp2.TabIndex = 61;
            this.lblHp2.Text = "Press F1 For Help";
            this.lblHp2.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(282, 91);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 60;
            this.label2.Text = "*";
            // 
            // LblHp3
            // 
            this.LblHp3.AutoSize = true;
            this.LblHp3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp3.ForeColor = System.Drawing.Color.Blue;
            this.LblHp3.Location = new System.Drawing.Point(295, 90);
            this.LblHp3.Name = "LblHp3";
            this.LblHp3.Size = new System.Drawing.Size(105, 15);
            this.LblHp3.TabIndex = 59;
            this.LblHp3.Text = "Press F1 For Help";
            this.LblHp3.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(282, 39);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 58;
            this.label1.Text = "*";
            // 
            // lblOrdQty
            // 
            this.lblOrdQty.AutoSize = true;
            this.lblOrdQty.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.lblOrdQty.Cursor = System.Windows.Forms.Cursors.Default;
            this.lblOrdQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblOrdQty.ForeColor = System.Drawing.Color.Black;
            this.lblOrdQty.Location = new System.Drawing.Point(434, 145);
            this.lblOrdQty.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblOrdQty.Name = "lblOrdQty";
            this.lblOrdQty.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.lblOrdQty.Size = new System.Drawing.Size(120, 15);
            this.lblOrdQty.TabIndex = 57;
            this.lblOrdQty.Text = "Minimum Order Qty :";
            this.lblOrdQty.Visible = false;
            // 
            // TxtOrdQty
            // 
            this.TxtOrdQty.AcceptsReturn = true;
            this.TxtOrdQty.BackColor = System.Drawing.Color.White;
            this.TxtOrdQty.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOrdQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOrdQty.Location = new System.Drawing.Point(559, 142);
            this.TxtOrdQty.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtOrdQty.MaxLength = 100;
            this.TxtOrdQty.Name = "TxtOrdQty";
            this.TxtOrdQty.Size = new System.Drawing.Size(151, 21);
            this.TxtOrdQty.TabIndex = 9;
            this.TxtOrdQty.Text = "0.00";
            this.TxtOrdQty.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtOrdQty.Visible = false;
            this.TxtOrdQty.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtOrdQty_KeyPress);
            // 
            // LblReQty
            // 
            this.LblReQty.AutoSize = true;
            this.LblReQty.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblReQty.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblReQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblReQty.ForeColor = System.Drawing.Color.Black;
            this.LblReQty.Location = new System.Drawing.Point(14, 143);
            this.LblReQty.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblReQty.Name = "LblReQty";
            this.LblReQty.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblReQty.Size = new System.Drawing.Size(110, 15);
            this.LblReQty.TabIndex = 55;
            this.LblReQty.Text = "Reorder Level Qty :";
            this.LblReQty.Visible = false;
            // 
            // TxtReQty
            // 
            this.TxtReQty.AcceptsReturn = true;
            this.TxtReQty.BackColor = System.Drawing.Color.White;
            this.TxtReQty.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtReQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtReQty.Location = new System.Drawing.Point(129, 142);
            this.TxtReQty.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtReQty.MaxLength = 100;
            this.TxtReQty.Name = "TxtReQty";
            this.TxtReQty.Size = new System.Drawing.Size(149, 21);
            this.TxtReQty.TabIndex = 8;
            this.TxtReQty.Text = "0.00";
            this.TxtReQty.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtReQty.Visible = false;
            this.TxtReQty.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtReQty_KeyPress);
            // 
            // LblMaxQty
            // 
            this.LblMaxQty.AutoSize = true;
            this.LblMaxQty.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblMaxQty.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblMaxQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMaxQty.ForeColor = System.Drawing.Color.Black;
            this.LblMaxQty.Location = new System.Drawing.Point(432, 118);
            this.LblMaxQty.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMaxQty.Name = "LblMaxQty";
            this.LblMaxQty.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblMaxQty.Size = new System.Drawing.Size(122, 15);
            this.LblMaxQty.TabIndex = 53;
            this.LblMaxQty.Text = "Maximum Stock Qty :";
            // 
            // TxtMaxQty
            // 
            this.TxtMaxQty.AcceptsReturn = true;
            this.TxtMaxQty.BackColor = System.Drawing.Color.White;
            this.TxtMaxQty.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMaxQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMaxQty.Location = new System.Drawing.Point(559, 115);
            this.TxtMaxQty.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtMaxQty.MaxLength = 100;
            this.TxtMaxQty.Name = "TxtMaxQty";
            this.TxtMaxQty.Size = new System.Drawing.Size(151, 21);
            this.TxtMaxQty.TabIndex = 7;
            this.TxtMaxQty.Text = "0.00";
            this.TxtMaxQty.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtMaxQty.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMaxQty_KeyPress);
            // 
            // LblMinQty
            // 
            this.LblMinQty.AutoSize = true;
            this.LblMinQty.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblMinQty.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblMinQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMinQty.ForeColor = System.Drawing.Color.Black;
            this.LblMinQty.Location = new System.Drawing.Point(5, 116);
            this.LblMinQty.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMinQty.Name = "LblMinQty";
            this.LblMinQty.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblMinQty.Size = new System.Drawing.Size(119, 15);
            this.LblMinQty.TabIndex = 51;
            this.LblMinQty.Text = "Minimum Stock Qty :";
            // 
            // TxtMinQty
            // 
            this.TxtMinQty.AcceptsReturn = true;
            this.TxtMinQty.BackColor = System.Drawing.Color.White;
            this.TxtMinQty.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMinQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMinQty.Location = new System.Drawing.Point(129, 115);
            this.TxtMinQty.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtMinQty.MaxLength = 100;
            this.TxtMinQty.Name = "TxtMinQty";
            this.TxtMinQty.Size = new System.Drawing.Size(149, 21);
            this.TxtMinQty.TabIndex = 6;
            this.TxtMinQty.Text = "0.00";
            this.TxtMinQty.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtMinQty.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMinQty_KeyPress);
            // 
            // LblCost
            // 
            this.LblCost.AutoSize = true;
            this.LblCost.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblCost.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCost.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCost.ForeColor = System.Drawing.Color.Black;
            this.LblCost.Location = new System.Drawing.Point(517, 91);
            this.LblCost.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblCost.Name = "LblCost";
            this.LblCost.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCost.Size = new System.Drawing.Size(37, 15);
            this.LblCost.TabIndex = 49;
            this.LblCost.Text = "Cost :";
            // 
            // TxtCost
            // 
            this.TxtCost.AcceptsReturn = true;
            this.TxtCost.BackColor = System.Drawing.Color.White;
            this.TxtCost.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCost.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCost.Location = new System.Drawing.Point(559, 89);
            this.TxtCost.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCost.MaxLength = 100;
            this.TxtCost.Name = "TxtCost";
            this.TxtCost.Size = new System.Drawing.Size(151, 21);
            this.TxtCost.TabIndex = 5;
            this.TxtCost.Text = "0.00";
            this.TxtCost.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtCost.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCost_KeyPress);
            // 
            // TxtProductName
            // 
            this.TxtProductName.AcceptsReturn = true;
            this.TxtProductName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtProductName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProductName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtProductName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProductName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtProductName.Location = new System.Drawing.Point(559, 63);
            this.TxtProductName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtProductName.MaxLength = 100;
            this.TxtProductName.Name = "TxtProductName";
            this.TxtProductName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtProductName.Size = new System.Drawing.Size(151, 21);
            this.TxtProductName.TabIndex = 3;
            this.TxtProductName.Tag = "S Product Name";
            // 
            // Txtproductcode
            // 
            this.Txtproductcode.AcceptsReturn = true;
            this.Txtproductcode.BackColor = System.Drawing.SystemColors.Window;
            this.Txtproductcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtproductcode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.Txtproductcode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Txtproductcode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.Txtproductcode.Location = new System.Drawing.Point(129, 62);
            this.Txtproductcode.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.Txtproductcode.MaxLength = 100;
            this.Txtproductcode.Name = "Txtproductcode";
            this.Txtproductcode.ReadOnly = true;
            this.Txtproductcode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.Txtproductcode.Size = new System.Drawing.Size(149, 21);
            this.Txtproductcode.TabIndex = 2;
            this.Txtproductcode.Tag = "S Product Code";
            // 
            // Lblproductcode
            // 
            this.Lblproductcode.AutoSize = true;
            this.Lblproductcode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Lblproductcode.Cursor = System.Windows.Forms.Cursors.Default;
            this.Lblproductcode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblproductcode.ForeColor = System.Drawing.Color.Black;
            this.Lblproductcode.Location = new System.Drawing.Point(39, 66);
            this.Lblproductcode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.Lblproductcode.Name = "Lblproductcode";
            this.Lblproductcode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.Lblproductcode.Size = new System.Drawing.Size(87, 15);
            this.Lblproductcode.TabIndex = 45;
            this.Lblproductcode.Text = "Product Code :";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(714, 66);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(13, 16);
            this.LblS3.TabIndex = 43;
            this.LblS3.Text = "*";
            // 
            // LblProductName
            // 
            this.LblProductName.AutoSize = true;
            this.LblProductName.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblProductName.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblProductName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblProductName.ForeColor = System.Drawing.Color.Black;
            this.LblProductName.Location = new System.Drawing.Point(463, 66);
            this.LblProductName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblProductName.Name = "LblProductName";
            this.LblProductName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblProductName.Size = new System.Drawing.Size(92, 15);
            this.LblProductName.TabIndex = 41;
            this.LblProductName.Text = "Product Name :";
            // 
            // lbls2
            // 
            this.lbls2.AutoSize = true;
            this.lbls2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls2.ForeColor = System.Drawing.Color.Blue;
            this.lbls2.Location = new System.Drawing.Point(713, 39);
            this.lbls2.Name = "lbls2";
            this.lbls2.Size = new System.Drawing.Size(13, 16);
            this.lbls2.TabIndex = 40;
            this.lbls2.Text = "*";
            // 
            // groupBox6
            // 
            this.groupBox6.Controls.Add(this.lblmantory);
            this.groupBox6.Controls.Add(this.BtnCancel);
            this.groupBox6.Controls.Add(this.BtnSubmit);
            this.groupBox6.Location = new System.Drawing.Point(9, 284);
            this.groupBox6.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.groupBox6.Name = "groupBox6";
            this.groupBox6.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.groupBox6.Size = new System.Drawing.Size(843, 55);
            this.groupBox6.TabIndex = 5;
            this.groupBox6.TabStop = false;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(422, 16);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 1;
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
            this.BtnSubmit.Location = new System.Drawing.Point(321, 16);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 0;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TbCtrlSupplier
            // 
            this.TbCtrlSupplier.Controls.Add(this.Add);
            this.TbCtrlSupplier.Controls.Add(this.Edit);
            this.TbCtrlSupplier.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlSupplier.Location = new System.Drawing.Point(-3, -1);
            this.TbCtrlSupplier.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TbCtrlSupplier.Name = "TbCtrlSupplier";
            this.TbCtrlSupplier.SelectedIndex = 0;
            this.TbCtrlSupplier.Size = new System.Drawing.Size(875, 399);
            this.TbCtrlSupplier.TabIndex = 0;
            this.TbCtrlSupplier.SelectedIndexChanged += new System.EventHandler(this.TbCtrlSupplier_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.TbCtrlVender1);
            this.Add.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(867, 371);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // TbCtrlVender1
            // 
            this.TbCtrlVender1.Controls.Add(this.ProductDetails);
            this.TbCtrlVender1.Controls.Add(this.tabPage1);
            this.TbCtrlVender1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlVender1.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.TbCtrlVender1.ItemSize = new System.Drawing.Size(200, 23);
            this.TbCtrlVender1.Location = new System.Drawing.Point(-2, 1);
            this.TbCtrlVender1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TbCtrlVender1.Name = "TbCtrlVender1";
            this.TbCtrlVender1.SelectedIndex = 0;
            this.TbCtrlVender1.Size = new System.Drawing.Size(866, 475);
            this.TbCtrlVender1.SizeMode = System.Windows.Forms.TabSizeMode.Fixed;
            this.TbCtrlVender1.TabIndex = 0;
            // 
            // ProductDetails
            // 
            this.ProductDetails.BackColor = System.Drawing.Color.Transparent;
            this.ProductDetails.Controls.Add(this.groupBox6);
            this.ProductDetails.Controls.Add(this.groupBox1);
            this.ProductDetails.Location = new System.Drawing.Point(4, 27);
            this.ProductDetails.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.ProductDetails.Name = "ProductDetails";
            this.ProductDetails.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.ProductDetails.Size = new System.Drawing.Size(858, 444);
            this.ProductDetails.TabIndex = 0;
            this.ProductDetails.Text = "Product Details";
            // 
            // tabPage1
            // 
            this.tabPage1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.tabPage1.Controls.Add(this.CobTax);
            this.tabPage1.Controls.Add(this.LblTax);
            this.tabPage1.Controls.Add(this.CobExDuty);
            this.tabPage1.Controls.Add(this.LblExDutys);
            this.tabPage1.Controls.Add(this.LblTarNo);
            this.tabPage1.Controls.Add(this.TxtTarNo);
            this.tabPage1.Controls.Add(this.lblComName);
            this.tabPage1.Controls.Add(this.TxtComName);
            this.tabPage1.Location = new System.Drawing.Point(4, 27);
            this.tabPage1.Name = "tabPage1";
            this.tabPage1.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage1.Size = new System.Drawing.Size(858, 444);
            this.tabPage1.TabIndex = 1;
            this.tabPage1.Text = "Commercial & Tax";
            // 
            // CobTax
            // 
            this.CobTax.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CobTax.FormattingEnabled = true;
            this.CobTax.Items.AddRange(new object[] {
            "Yes",
            "No"});
            this.CobTax.Location = new System.Drawing.Point(576, 42);
            this.CobTax.Name = "CobTax";
            this.CobTax.Size = new System.Drawing.Size(149, 23);
            this.CobTax.TabIndex = 88;
            // 
            // LblTax
            // 
            this.LblTax.AutoSize = true;
            this.LblTax.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTax.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTax.Location = new System.Drawing.Point(540, 46);
            this.LblTax.Name = "LblTax";
            this.LblTax.Size = new System.Drawing.Size(33, 15);
            this.LblTax.TabIndex = 87;
            this.LblTax.Text = "Tax :";
            // 
            // CobExDuty
            // 
            this.CobExDuty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CobExDuty.FormattingEnabled = true;
            this.CobExDuty.Items.AddRange(new object[] {
            "Yes",
            "No"});
            this.CobExDuty.Location = new System.Drawing.Point(131, 42);
            this.CobExDuty.Name = "CobExDuty";
            this.CobExDuty.Size = new System.Drawing.Size(149, 23);
            this.CobExDuty.TabIndex = 86;
            // 
            // LblExDutys
            // 
            this.LblExDutys.AutoSize = true;
            this.LblExDutys.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblExDutys.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblExDutys.Location = new System.Drawing.Point(54, 46);
            this.LblExDutys.Name = "LblExDutys";
            this.LblExDutys.Size = new System.Drawing.Size(76, 15);
            this.LblExDutys.TabIndex = 85;
            this.LblExDutys.Text = "Excise Duty :";
            // 
            // LblTarNo
            // 
            this.LblTarNo.AutoSize = true;
            this.LblTarNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblTarNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblTarNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTarNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTarNo.Location = new System.Drawing.Point(514, 20);
            this.LblTarNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTarNo.Name = "LblTarNo";
            this.LblTarNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblTarNo.Size = new System.Drawing.Size(59, 15);
            this.LblTarNo.TabIndex = 8;
            this.LblTarNo.Text = "Tariff No :";
            // 
            // TxtTarNo
            // 
            this.TxtTarNo.AcceptsReturn = true;
            this.TxtTarNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTarNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtTarNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTarNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtTarNo.Location = new System.Drawing.Point(576, 17);
            this.TxtTarNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTarNo.MaxLength = 100;
            this.TxtTarNo.Name = "TxtTarNo";
            this.TxtTarNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtTarNo.Size = new System.Drawing.Size(149, 21);
            this.TxtTarNo.TabIndex = 7;
            this.TxtTarNo.Tag = "";
            // 
            // lblComName
            // 
            this.lblComName.AutoSize = true;
            this.lblComName.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.lblComName.Cursor = System.Windows.Forms.Cursors.Default;
            this.lblComName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblComName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.lblComName.Location = new System.Drawing.Point(18, 18);
            this.lblComName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblComName.Name = "lblComName";
            this.lblComName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.lblComName.Size = new System.Drawing.Size(112, 15);
            this.lblComName.TabIndex = 6;
            this.lblComName.Text = "Commodity Name :";
            // 
            // TxtComName
            // 
            this.TxtComName.AcceptsReturn = true;
            this.TxtComName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtComName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtComName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtComName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtComName.Location = new System.Drawing.Point(131, 16);
            this.TxtComName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtComName.MaxLength = 100;
            this.TxtComName.Name = "TxtComName";
            this.TxtComName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtComName.Size = new System.Drawing.Size(149, 21);
            this.TxtComName.TabIndex = 5;
            this.TxtComName.Tag = "";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.LblEditF1);
            this.Edit.Controls.Add(this.TxtSCategory);
            this.Edit.Controls.Add(this.LblSProduct);
            this.Edit.Controls.Add(this.GridProduct);
            this.Edit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(867, 371);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(606, 6);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 14;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblEditF1
            // 
            this.LblEditF1.AutoSize = true;
            this.LblEditF1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEditF1.ForeColor = System.Drawing.Color.Blue;
            this.LblEditF1.Location = new System.Drawing.Point(343, 12);
            this.LblEditF1.Name = "LblEditF1";
            this.LblEditF1.Size = new System.Drawing.Size(105, 15);
            this.LblEditF1.TabIndex = 13;
            this.LblEditF1.Text = "Press F1 For Help";
            this.LblEditF1.Visible = false;
            // 
            // TxtSCategory
            // 
            this.TxtSCategory.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSCategory.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSCategory.Location = new System.Drawing.Point(230, 9);
            this.TxtSCategory.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSCategory.MaxLength = 50;
            this.TxtSCategory.Name = "TxtSCategory";
            this.TxtSCategory.Size = new System.Drawing.Size(110, 21);
            this.TxtSCategory.TabIndex = 12;
            this.TxtSCategory.Tag = "";
            this.TxtSCategory.TextChanged += new System.EventHandler(this.TxtSSupplierCode_TextChanged);
            this.TxtSCategory.DoubleClick += new System.EventHandler(this.TxtSSupplierCode_DoubleClick);
            this.TxtSCategory.Enter += new System.EventHandler(this.TxtSSupplierCode_Enter);
            this.TxtSCategory.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSSupplierCode_KeyDown);
            this.TxtSCategory.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSSupplierCode_KeyPress);
            this.TxtSCategory.Leave += new System.EventHandler(this.TxtSSupplierCode_Leave);
            // 
            // LblSProduct
            // 
            this.LblSProduct.AutoSize = true;
            this.LblSProduct.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSProduct.Location = new System.Drawing.Point(131, 12);
            this.LblSProduct.Name = "LblSProduct";
            this.LblSProduct.Size = new System.Drawing.Size(87, 15);
            this.LblSProduct.TabIndex = 11;
            this.LblSProduct.Text = "Product Code :";
            // 
            // GridProduct
            // 
            this.GridProduct.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GridProduct.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GridProduct.ColumnHeadersHeight = 40;
            this.GridProduct.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GridProduct.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn1,
            this.dataGridViewTextBoxColumn2,
            this.dataGridViewTextBoxColumn3,
            this.Column7});
            this.GridProduct.GridColor = System.Drawing.Color.Black;
            this.GridProduct.Location = new System.Drawing.Point(116, 52);
            this.GridProduct.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GridProduct.Name = "GridProduct";
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GridProduct.RowHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GridProduct.RowHeadersWidth = 70;
            this.GridProduct.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GridProduct.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GridProduct.Size = new System.Drawing.Size(635, 303);
            this.GridProduct.TabIndex = 8;
            this.GridProduct.Tag = "";
            this.GridProduct.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GridSupplier_CellContentClick);
            this.GridProduct.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GridSupplier_RowsAdded);
            this.GridProduct.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GridSupplier_RowsRemoved);
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.Width = 70;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            this.dataGridViewImageColumn2.Width = 70;
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Product Code";
            this.dataGridViewTextBoxColumn1.MaxInputLength = 100;
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 170;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Product Name";
            this.dataGridViewTextBoxColumn2.MaxInputLength = 100;
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 250;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "Edit";
            this.dataGridViewTextBoxColumn3.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewTextBoxColumn3.Image")));
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn3.Width = 70;
            // 
            // Column7
            // 
            this.Column7.HeaderText = "Delete";
            this.Column7.Image = ((System.Drawing.Image)(resources.GetObject("Column7.Image")));
            this.Column7.Name = "Column7";
            this.Column7.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column7.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            this.Column7.Width = 70;
            // 
            // FrmProductDetails
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(872, 398);
            this.Controls.Add(this.TbCtrlSupplier);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProductDetails";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Product Details";
            this.Activated += new System.EventHandler(this.FrmVendor_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmVendor_FormClosing);
            this.Load += new System.EventHandler(this.FrmVendor_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmVendor_KeyPress);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox6.ResumeLayout(false);
            this.groupBox6.PerformLayout();
            this.TbCtrlSupplier.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.TbCtrlVender1.ResumeLayout(false);
            this.ProductDetails.ResumeLayout(false);
            this.tabPage1.ResumeLayout(false);
            this.tabPage1.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridProduct)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        public System.Windows.Forms.TextBox TxtCategory;
        public System.Windows.Forms.TextBox TxtGroup;
        public System.Windows.Forms.Label lblUom;
        public System.Windows.Forms.Label LblGroup;
        public System.Windows.Forms.Label LblCategory;
        private System.Windows.Forms.TextBox TxtUom;
        private System.Windows.Forms.Label lbls1;
        private System.Windows.Forms.Label lblhelp;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label lblmantory;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox6;
        private System.Windows.Forms.TabControl TbCtrlSupplier;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private DataGridViewEx GridProduct;
        private System.Windows.Forms.Label LblSProduct;
        private System.Windows.Forms.TextBox TxtSCategory;
        private System.Windows.Forms.Label LblEditF1;
        private System.Windows.Forms.Button BtnShowAll;
        public System.Windows.Forms.Label LblProductName;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label lbls2;
        private System.Windows.Forms.TabControl TbCtrlVender1;
        internal System.Windows.Forms.TabPage ProductDetails;
        public System.Windows.Forms.Label Lblproductcode;
        public System.Windows.Forms.TextBox Txtproductcode;
        public System.Windows.Forms.TextBox TxtProductName;
        public System.Windows.Forms.Label LblCost;
        private System.Windows.Forms.TextBox TxtCost;
        public System.Windows.Forms.Label LblMinQty;
        private System.Windows.Forms.TextBox TxtMinQty;
        public System.Windows.Forms.Label LblMaxQty;
        private System.Windows.Forms.TextBox TxtMaxQty;
        public System.Windows.Forms.Label LblReQty;
        private System.Windows.Forms.TextBox TxtReQty;
        public System.Windows.Forms.Label lblOrdQty;
        private System.Windows.Forms.TextBox TxtOrdQty;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label lblHp2;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label LblHp3;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.TabPage tabPage1;
        public System.Windows.Forms.Label lblComName;
        public System.Windows.Forms.TextBox TxtComName;
        public System.Windows.Forms.Label LblTarNo;
        public System.Windows.Forms.TextBox TxtTarNo;
        private System.Windows.Forms.ComboBox CobTax;
        private System.Windows.Forms.Label LblTax;
        private System.Windows.Forms.ComboBox CobExDuty;
        private System.Windows.Forms.Label LblExDutys;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.CheckBox chkRev;
        public System.Windows.Forms.TextBox TxtReason;
        public System.Windows.Forms.Label LblReason;
        public System.Windows.Forms.TextBox txtRevDate;
        public System.Windows.Forms.TextBox txtRevNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewImageColumn Column7;

    }
}