namespace SWOT_MFG
{
    partial class FrmElectricalItemsData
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmElectricalItemsData));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.tabPage1 = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.LblInsRow = new System.Windows.Forms.Label();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.FlxElectricSpec = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.CmbItem = new System.Windows.Forms.ComboBox();
            this.label5 = new System.Windows.Forms.Label();
            this.panel1 = new System.Windows.Forms.Panel();
            this.pictureBox1 = new System.Windows.Forms.PictureBox();
            this.txtprice = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.txtuom = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.BtnPreview1 = new System.Windows.Forms.Button();
            this.TxtCert1 = new System.Windows.Forms.TextBox();
            this.BtnBrowse1 = new System.Windows.Forms.Button();
            this.TxtElectricitemCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label10 = new System.Windows.Forms.Label();
            this.txtelectricitemname = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblCode = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.tabPage2 = new System.Windows.Forms.TabPage();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.button2 = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdArea = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblHelp = new System.Windows.Forms.Label();
            this.TxtSAreaCode = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.tabControl1.SuspendLayout();
            this.tabPage1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxElectricSpec)).BeginInit();
            this.GrpAdd.SuspendLayout();
            this.panel1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).BeginInit();
            this.tabPage2.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdArea)).BeginInit();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.tabPage1);
            this.tabControl1.Controls.Add(this.tabPage2);
            this.tabControl1.Location = new System.Drawing.Point(1, -1);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(972, 529);
            this.tabControl1.TabIndex = 26;
            // 
            // tabPage1
            // 
            this.tabPage1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.tabPage1.Controls.Add(this.groupBox2);
            this.tabPage1.Controls.Add(this.GrpAdd);
            this.tabPage1.Controls.Add(this.BtnCancel);
            this.tabPage1.Controls.Add(this.BtnSubmit);
            this.tabPage1.Controls.Add(this.LblMandatory);
            this.tabPage1.Location = new System.Drawing.Point(4, 22);
            this.tabPage1.Name = "tabPage1";
            this.tabPage1.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage1.Size = new System.Drawing.Size(964, 503);
            this.tabPage1.TabIndex = 0;
            this.tabPage1.Text = "Add";
            this.tabPage1.Click += new System.EventHandler(this.tabPage1_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.LblInsRow);
            this.groupBox2.Controls.Add(this.LblDelRow);
            this.groupBox2.Controls.Add(this.FlxElectricSpec);
            this.groupBox2.Location = new System.Drawing.Point(7, 157);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(949, 290);
            this.groupBox2.TabIndex = 27;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = "  ";
            // 
            // LblInsRow
            // 
            this.LblInsRow.AutoSize = true;
            this.LblInsRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblInsRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsRow.Location = new System.Drawing.Point(112, 15);
            this.LblInsRow.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblInsRow.Name = "LblInsRow";
            this.LblInsRow.Size = new System.Drawing.Size(129, 15);
            this.LblInsRow.TabIndex = 6763;
            this.LblInsRow.Text = "Press F3 To Insert Row";
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblDelRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(350, 15);
            this.LblDelRow.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(131, 15);
            this.LblDelRow.TabIndex = 6764;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            // 
            // FlxElectricSpec
            // 
            this.FlxElectricSpec.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlxElectricSpec.ColumnInfo = resources.GetString("FlxElectricSpec.ColumnInfo");
            this.FlxElectricSpec.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxElectricSpec.Location = new System.Drawing.Point(14, 33);
            this.FlxElectricSpec.Name = "FlxElectricSpec";
            this.FlxElectricSpec.Rows.Count = 2;
            this.FlxElectricSpec.Rows.DefaultSize = 20;
            this.FlxElectricSpec.Size = new System.Drawing.Size(925, 242);
            this.FlxElectricSpec.TabIndex = 6761;
            this.FlxElectricSpec.TabStop = false;
            this.FlxElectricSpec.Tag = "";
            this.FlxElectricSpec.KeyDown += new System.Windows.Forms.KeyEventHandler(this.c1FlexGrid1_KeyDown);
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.CmbItem);
            this.GrpAdd.Controls.Add(this.label5);
            this.GrpAdd.Controls.Add(this.panel1);
            this.GrpAdd.Controls.Add(this.txtprice);
            this.GrpAdd.Controls.Add(this.label4);
            this.GrpAdd.Controls.Add(this.txtuom);
            this.GrpAdd.Controls.Add(this.label3);
            this.GrpAdd.Controls.Add(this.BtnPreview1);
            this.GrpAdd.Controls.Add(this.TxtCert1);
            this.GrpAdd.Controls.Add(this.BtnBrowse1);
            this.GrpAdd.Controls.Add(this.TxtElectricitemCode);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.label10);
            this.GrpAdd.Controls.Add(this.txtelectricitemname);
            this.GrpAdd.Controls.Add(this.label6);
            this.GrpAdd.Controls.Add(this.CmbType);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.LblCode);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(7, 6);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrpAdd.Size = new System.Drawing.Size(957, 146);
            this.GrpAdd.TabIndex = 2;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = " ";
            // 
            // CmbItem
            // 
            this.CmbItem.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbItem.FormattingEnabled = true;
            this.CmbItem.Location = new System.Drawing.Point(138, 76);
            this.CmbItem.Name = "CmbItem";
            this.CmbItem.Size = new System.Drawing.Size(244, 23);
            this.CmbItem.TabIndex = 196;
            this.CmbItem.Tag = "S";
            this.CmbItem.SelectedIndexChanged += new System.EventHandler(this.CmbItem_SelectedIndexChanged);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(100, 80);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(37, 15);
            this.label5.TabIndex = 195;
            this.label5.Text = "Item :";
            // 
            // panel1
            // 
            this.panel1.Controls.Add(this.pictureBox1);
            this.panel1.Location = new System.Drawing.Point(797, 17);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(155, 117);
            this.panel1.TabIndex = 27;
            // 
            // pictureBox1
            // 
            this.pictureBox1.Location = new System.Drawing.Point(3, 4);
            this.pictureBox1.Name = "pictureBox1";
            this.pictureBox1.Size = new System.Drawing.Size(149, 108);
            this.pictureBox1.TabIndex = 27;
            this.pictureBox1.TabStop = false;
            this.pictureBox1.Visible = false;
            // 
            // txtprice
            // 
            this.txtprice.BackColor = System.Drawing.Color.White;
            this.txtprice.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtprice.Location = new System.Drawing.Point(504, 112);
            this.txtprice.Name = "txtprice";
            this.txtprice.Size = new System.Drawing.Size(239, 21);
            this.txtprice.TabIndex = 194;
            this.txtprice.Tag = "";
            this.txtprice.Visible = false;
            this.txtprice.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtprice_KeyPress);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(466, 114);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(38, 15);
            this.label4.TabIndex = 193;
            this.label4.Text = "Price:";
            this.label4.Visible = false;
            // 
            // txtuom
            // 
            this.txtuom.BackColor = System.Drawing.Color.White;
            this.txtuom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtuom.Location = new System.Drawing.Point(137, 108);
            this.txtuom.Name = "txtuom";
            this.txtuom.ReadOnly = true;
            this.txtuom.Size = new System.Drawing.Size(239, 21);
            this.txtuom.TabIndex = 192;
            this.txtuom.Tag = "S UOM ";
            this.txtuom.DoubleClick += new System.EventHandler(this.txtuom_DoubleClick);
            this.txtuom.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtuom_KeyDown);
            this.txtuom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtuom_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(100, 114);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(37, 15);
            this.label3.TabIndex = 191;
            this.label3.Text = "Uom:";
            // 
            // BtnPreview1
            // 
            this.BtnPreview1.BackColor = System.Drawing.Color.White;
            this.BtnPreview1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPreview1.BackgroundImage")));
            this.BtnPreview1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPreview1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPreview1.ForeColor = System.Drawing.Color.White;
            this.BtnPreview1.Location = new System.Drawing.Point(515, 69);
            this.BtnPreview1.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnPreview1.Name = "BtnPreview1";
            this.BtnPreview1.Size = new System.Drawing.Size(100, 34);
            this.BtnPreview1.TabIndex = 189;
            this.BtnPreview1.Text = "&Preview";
            this.BtnPreview1.UseVisualStyleBackColor = false;
            this.BtnPreview1.Visible = false;
            this.BtnPreview1.Click += new System.EventHandler(this.BtnPreview1_Click);
            // 
            // TxtCert1
            // 
            this.TxtCert1.BackColor = System.Drawing.Color.White;
            this.TxtCert1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCert1.Location = new System.Drawing.Point(139, 76);
            this.TxtCert1.Name = "TxtCert1";
            this.TxtCert1.ReadOnly = true;
            this.TxtCert1.Size = new System.Drawing.Size(239, 21);
            this.TxtCert1.TabIndex = 188;
            this.TxtCert1.Tag = "";
            this.TxtCert1.Visible = false;
            // 
            // BtnBrowse1
            // 
            this.BtnBrowse1.BackColor = System.Drawing.Color.White;
            this.BtnBrowse1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnBrowse1.BackgroundImage")));
            this.BtnBrowse1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnBrowse1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnBrowse1.ForeColor = System.Drawing.Color.White;
            this.BtnBrowse1.Location = new System.Drawing.Point(407, 70);
            this.BtnBrowse1.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnBrowse1.Name = "BtnBrowse1";
            this.BtnBrowse1.Size = new System.Drawing.Size(100, 34);
            this.BtnBrowse1.TabIndex = 189;
            this.BtnBrowse1.Text = "&Browse";
            this.BtnBrowse1.UseVisualStyleBackColor = false;
            this.BtnBrowse1.Visible = false;
            this.BtnBrowse1.Click += new System.EventHandler(this.BtnBrowse1_Click);
            // 
            // TxtElectricitemCode
            // 
            this.TxtElectricitemCode.BackColor = System.Drawing.Color.LightGray;
            this.TxtElectricitemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtElectricitemCode.Enabled = false;
            this.TxtElectricitemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtElectricitemCode.Location = new System.Drawing.Point(137, 19);
            this.TxtElectricitemCode.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtElectricitemCode.MaxLength = 50;
            this.TxtElectricitemCode.Name = "TxtElectricitemCode";
            this.TxtElectricitemCode.Size = new System.Drawing.Size(110, 21);
            this.TxtElectricitemCode.TabIndex = 27;
            this.TxtElectricitemCode.Tag = "S Area Code";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(92, 21);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(45, 15);
            this.label1.TabIndex = 28;
            this.label1.Text = " Code :";
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(444, 45);
            this.label10.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(114, 15);
            this.label10.TabIndex = 26;
            this.label10.Text = "Component Name :";
            // 
            // txtelectricitemname
            // 
            this.txtelectricitemname.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtelectricitemname.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtelectricitemname.Location = new System.Drawing.Point(559, 43);
            this.txtelectricitemname.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.txtelectricitemname.MaxLength = 150;
            this.txtelectricitemname.Name = "txtelectricitemname";
            this.txtelectricitemname.ReadOnly = true;
            this.txtelectricitemname.Size = new System.Drawing.Size(231, 21);
            this.txtelectricitemname.TabIndex = 25;
            this.txtelectricitemname.Tag = "";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(424, 48);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(12, 15);
            this.label6.TabIndex = 17;
            this.label6.Text = "*";
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Resistor",
            "Capacitor",
            "Diode",
            "Jumper",
            "Transformer",
            "Coil",
            "Others",
            "Main Item"});
            this.CmbType.Location = new System.Drawing.Point(139, 45);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(244, 23);
            this.CmbType.TabIndex = 14;
            this.CmbType.Tag = "S";
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(382, 49);
            this.LblS1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // LblCode
            // 
            this.LblCode.AutoSize = true;
            this.LblCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCode.Location = new System.Drawing.Point(9, 50);
            this.LblCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblCode.Name = "LblCode";
            this.LblCode.Size = new System.Drawing.Size(128, 15);
            this.LblCode.TabIndex = 4;
            this.LblCode.Text = "Component Category :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(-2, 79);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(143, 15);
            this.label2.TabIndex = 190;
            this.label2.Text = "ComponentImage Load :";
            this.label2.Visible = false;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(424, 460);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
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
            this.BtnSubmit.Location = new System.Drawing.Point(324, 460);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(584, 472);
            this.LblMandatory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // tabPage2
            // 
            this.tabPage2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.tabPage2.Controls.Add(this.groupBox1);
            this.tabPage2.Location = new System.Drawing.Point(4, 22);
            this.tabPage2.Name = "tabPage2";
            this.tabPage2.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage2.Size = new System.Drawing.Size(964, 503);
            this.tabPage2.TabIndex = 1;
            this.tabPage2.Text = "Edit";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.button2);
            this.groupBox1.Controls.Add(this.BtnShowAll);
            this.groupBox1.Controls.Add(this.GrdArea);
            this.groupBox1.Controls.Add(this.LblHelp);
            this.groupBox1.Controls.Add(this.TxtSAreaCode);
            this.groupBox1.Controls.Add(this.label9);
            this.groupBox1.Location = new System.Drawing.Point(5, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(865, 449);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = " ";
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.White;
            this.button2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button2.BackgroundImage")));
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.White;
            this.button2.Location = new System.Drawing.Point(502, 16);
            this.button2.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(88, 34);
            this.button2.TabIndex = 6761;
            this.button2.Text = "Get";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(406, 17);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(88, 34);
            this.BtnShowAll.TabIndex = 6760;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdArea
            // 
            this.GrdArea.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdArea.ColumnInfo = resources.GetString("GrdArea.ColumnInfo");
            this.GrdArea.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdArea.Location = new System.Drawing.Point(4, 55);
            this.GrdArea.Name = "GrdArea";
            this.GrdArea.Rows.Count = 2;
            this.GrdArea.Rows.DefaultSize = 20;
            this.GrdArea.Size = new System.Drawing.Size(854, 388);
            this.GrdArea.TabIndex = 6759;
            this.GrdArea.TabStop = false;
            this.GrdArea.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdArea_MouseClick);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(219, 27);
            this.LblHelp.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 6757;
            this.LblHelp.Text = "Press F1 For Help";
            // 
            // TxtSAreaCode
            // 
            this.TxtSAreaCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSAreaCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSAreaCode.Location = new System.Drawing.Point(103, 24);
            this.TxtSAreaCode.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtSAreaCode.Name = "TxtSAreaCode";
            this.TxtSAreaCode.Size = new System.Drawing.Size(110, 21);
            this.TxtSAreaCode.TabIndex = 6755;
            this.TxtSAreaCode.Tag = "";
            this.TxtSAreaCode.DoubleClick += new System.EventHandler(this.TxtSAreaCode_DoubleClick);
            this.TxtSAreaCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSAreaCode_KeyDown);
            this.TxtSAreaCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSAreaCode_KeyPress);
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(16, 27);
            this.label9.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(88, 15);
            this.label9.TabIndex = 6758;
            this.label9.Text = "Item Category :";
            // 
            // openFileDialog1
            // 
            this.openFileDialog1.FileName = "openFileDialog1";
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.DataPropertyName = "EType";
            this.dataGridViewTextBoxColumn1.HeaderText = "EType";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.DataPropertyName = "Code";
            this.dataGridViewTextBoxColumn2.HeaderText = "Code";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 200;
            // 
            // FrmElectricalItemsData
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(974, 528);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmElectricalItemsData";
            this.Tag = "ComponentMaster";
            this.Text = "Component Master";
            this.Load += new System.EventHandler(this.FrmElectricalItemsData_Load);
            this.tabControl1.ResumeLayout(false);
            this.tabPage1.ResumeLayout(false);
            this.tabPage1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxElectricSpec)).EndInit();
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.panel1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).EndInit();
            this.tabPage2.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdArea)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage tabPage1;
        private System.Windows.Forms.TabPage tabPage2;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.TextBox txtelectricitemname;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblCode;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.TextBox TxtSAreaCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdArea;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxElectricSpec;
        private System.Windows.Forms.TextBox TxtElectricitemCode;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblInsRow;
        private System.Windows.Forms.Label LblDelRow;
        private System.Windows.Forms.OpenFileDialog openFileDialog1;
        private System.Windows.Forms.TextBox TxtCert1;
        private System.Windows.Forms.Button BtnBrowse1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button BtnPreview1;
        private System.Windows.Forms.TextBox txtuom;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox txtprice;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.PictureBox pictureBox1;
        private System.Windows.Forms.ComboBox CmbItem;
        private System.Windows.Forms.Label label5;

    }
}