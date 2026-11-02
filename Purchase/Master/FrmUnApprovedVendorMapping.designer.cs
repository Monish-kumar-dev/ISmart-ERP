namespace SWOT_MFG
{
    partial class FrmUnApprovedVendorMapping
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmUnApprovedVendorMapping));
            this.TbCtrlSuppMatMap = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.LblRowIns = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.Grdvendordetails = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.TxtVendorCode = new System.Windows.Forms.TextBox();
            this.TxtPartyName = new System.Windows.Forms.TextBox();
            this.LblPartyName = new System.Windows.Forms.Label();
            this.LblPartyCode = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.button2 = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtCode = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.groupBox7 = new System.Windows.Forms.GroupBox();
            this.Page = new System.Windows.Forms.Label();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnGo = new System.Windows.Forms.Button();
            this.TxtPageNo = new System.Windows.Forms.TextBox();
            this.lblPageDesc = new System.Windows.Forms.Label();
            this.CmbPageSize = new System.Windows.Forms.ComboBox();
            this.GrdSSuppMap = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label26 = new System.Windows.Forms.Label();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TbCtrlSuppMatMap.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Grdvendordetails)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.Edit.SuspendLayout();
            this.groupBox7.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSSuppMap)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlSuppMatMap
            // 
            this.TbCtrlSuppMatMap.Controls.Add(this.Add);
            this.TbCtrlSuppMatMap.Controls.Add(this.Edit);
            this.TbCtrlSuppMatMap.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlSuppMatMap.Location = new System.Drawing.Point(-4, -2);
            this.TbCtrlSuppMatMap.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TbCtrlSuppMatMap.Name = "TbCtrlSuppMatMap";
            this.TbCtrlSuppMatMap.SelectedIndex = 0;
            this.TbCtrlSuppMatMap.Size = new System.Drawing.Size(648, 490);
            this.TbCtrlSuppMatMap.TabIndex = 0;
            this.TbCtrlSuppMatMap.TabStop = false;
            this.TbCtrlSuppMatMap.SelectedIndexChanged += new System.EventHandler(this.TbCtrlSuppMatMap_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.groupBox2);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(640, 462);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.LblDelRow);
            this.groupBox2.Controls.Add(this.LblRowIns);
            this.groupBox2.Controls.Add(this.LblHelp1);
            this.groupBox2.Controls.Add(this.Grdvendordetails);
            this.groupBox2.Location = new System.Drawing.Point(10, 171);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(609, 238);
            this.groupBox2.TabIndex = 262;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = "UnApproved ";
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblDelRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(357, 35);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(131, 15);
            this.LblDelRow.TabIndex = 262;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            this.LblDelRow.Visible = false;
            // 
            // LblRowIns
            // 
            this.LblRowIns.AutoSize = true;
            this.LblRowIns.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblRowIns.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowIns.ForeColor = System.Drawing.Color.Blue;
            this.LblRowIns.Location = new System.Drawing.Point(168, 35);
            this.LblRowIns.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblRowIns.Name = "LblRowIns";
            this.LblRowIns.Size = new System.Drawing.Size(129, 15);
            this.LblRowIns.TabIndex = 261;
            this.LblRowIns.Text = "Press F3 To Insert Row";
            this.LblRowIns.Visible = false;
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblHelp1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(68, 32);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(56, 15);
            this.LblHelp1.TabIndex = 15;
            this.LblHelp1.Text = "Press F1 ";
            this.LblHelp1.Visible = false;
            // 
            // Grdvendordetails
            // 
            this.Grdvendordetails.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.Grdvendordetails.AutoResize = true;
            this.Grdvendordetails.ColumnInfo = resources.GetString("Grdvendordetails.ColumnInfo");
            this.Grdvendordetails.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F);
            this.Grdvendordetails.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.Grdvendordetails.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.Grdvendordetails.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.Grdvendordetails.Location = new System.Drawing.Point(33, 64);
            this.Grdvendordetails.Name = "Grdvendordetails";
            this.Grdvendordetails.Rows.Count = 2;
            this.Grdvendordetails.Rows.DefaultSize = 21;
            this.Grdvendordetails.Size = new System.Drawing.Size(528, 160);
            this.Grdvendordetails.StyleInfo = resources.GetString("Grdvendordetails.StyleInfo");
            this.Grdvendordetails.TabIndex = 8;
            this.Grdvendordetails.Tag = "";
            this.Grdvendordetails.DoubleClick += new System.EventHandler(this.Grdvendordetails_DoubleClick);
            this.Grdvendordetails.Enter += new System.EventHandler(this.Grdvendordetails_Enter);
            this.Grdvendordetails.KeyDown += new System.Windows.Forms.KeyEventHandler(this.Grdvendordetails_KeyDown);
            this.Grdvendordetails.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Grdvendordetails_KeyPress);
            this.Grdvendordetails.Leave += new System.EventHandler(this.Grdvendordetails_Leave);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.LblHelp);
            this.groupBox1.Controls.Add(this.TxtVendorCode);
            this.groupBox1.Controls.Add(this.TxtPartyName);
            this.groupBox1.Controls.Add(this.LblPartyName);
            this.groupBox1.Controls.Add(this.LblPartyCode);
            this.groupBox1.Location = new System.Drawing.Point(12, 15);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(607, 131);
            this.groupBox1.TabIndex = 261;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Approved ";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblHelp.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(282, 42);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(56, 15);
            this.LblHelp.TabIndex = 44;
            this.LblHelp.Text = "Press F1 ";
            this.LblHelp.Visible = false;
            // 
            // TxtVendorCode
            // 
            this.TxtVendorCode.AcceptsReturn = true;
            this.TxtVendorCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtVendorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVendorCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtVendorCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVendorCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtVendorCode.Location = new System.Drawing.Point(122, 39);
            this.TxtVendorCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtVendorCode.MaxLength = 200;
            this.TxtVendorCode.Name = "TxtVendorCode";
            this.TxtVendorCode.Size = new System.Drawing.Size(153, 21);
            this.TxtVendorCode.TabIndex = 43;
            this.TxtVendorCode.Tag = "";
            this.TxtVendorCode.DoubleClick += new System.EventHandler(this.TxtVendorCode_DoubleClick);
            this.TxtVendorCode.Enter += new System.EventHandler(this.TxtVendorCode_Enter);
            this.TxtVendorCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtVendorCode_KeyDown);
            this.TxtVendorCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtVendorCode_KeyPress);
            this.TxtVendorCode.Leave += new System.EventHandler(this.TxtVendorCode_Leave);
            // 
            // TxtPartyName
            // 
            this.TxtPartyName.AcceptsReturn = true;
            this.TxtPartyName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPartyName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartyName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPartyName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartyName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPartyName.Location = new System.Drawing.Point(122, 80);
            this.TxtPartyName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtPartyName.MaxLength = 200;
            this.TxtPartyName.Name = "TxtPartyName";
            this.TxtPartyName.Size = new System.Drawing.Size(306, 21);
            this.TxtPartyName.TabIndex = 41;
            this.TxtPartyName.Tag = "";
            // 
            // LblPartyName
            // 
            this.LblPartyName.AutoSize = true;
            this.LblPartyName.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblPartyName.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblPartyName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPartyName.ForeColor = System.Drawing.Color.Black;
            this.LblPartyName.Location = new System.Drawing.Point(28, 82);
            this.LblPartyName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblPartyName.Name = "LblPartyName";
            this.LblPartyName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblPartyName.Size = new System.Drawing.Size(89, 15);
            this.LblPartyName.TabIndex = 42;
            this.LblPartyName.Text = "Vendor Name :";
            // 
            // LblPartyCode
            // 
            this.LblPartyCode.AutoSize = true;
            this.LblPartyCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblPartyCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblPartyCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPartyCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblPartyCode.Location = new System.Drawing.Point(38, 39);
            this.LblPartyCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblPartyCode.Name = "LblPartyCode";
            this.LblPartyCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblPartyCode.Size = new System.Drawing.Size(84, 15);
            this.LblPartyCode.TabIndex = 9;
            this.LblPartyCode.Text = "Vendor Code :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(361, 414);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 9;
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
            this.BtnSubmit.Location = new System.Drawing.Point(283, 414);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 8;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.button2);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.label1);
            this.Edit.Controls.Add(this.TxtCode);
            this.Edit.Controls.Add(this.label2);
            this.Edit.Controls.Add(this.groupBox7);
            this.Edit.Controls.Add(this.CmbPageSize);
            this.Edit.Controls.Add(this.GrdSSuppMap);
            this.Edit.Controls.Add(this.label26);
            this.Edit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(640, 462);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.White;
            this.button2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button2.BackgroundImage")));
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.White;
            this.button2.Location = new System.Drawing.Point(437, 47);
            this.button2.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(75, 30);
            this.button2.TabIndex = 48;
            this.button2.Text = "Get";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(516, 47);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 49;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(297, 50);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(56, 15);
            this.label1.TabIndex = 47;
            this.label1.Text = "Press F1 ";
            this.label1.Visible = false;
            // 
            // TxtCode
            // 
            this.TxtCode.AcceptsReturn = true;
            this.TxtCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCode.Location = new System.Drawing.Point(137, 47);
            this.TxtCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtCode.MaxLength = 200;
            this.TxtCode.Name = "TxtCode";
            this.TxtCode.Size = new System.Drawing.Size(153, 21);
            this.TxtCode.TabIndex = 46;
            this.TxtCode.Tag = "";
            this.TxtCode.DoubleClick += new System.EventHandler(this.TxtCode_DoubleClick);
            this.TxtCode.Enter += new System.EventHandler(this.TxtCode_Enter);
            this.TxtCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCode_KeyDown);
            this.TxtCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCode_KeyPress);
            this.TxtCode.Leave += new System.EventHandler(this.TxtCode_Leave);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(52, 49);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(84, 15);
            this.label2.TabIndex = 45;
            this.label2.Text = "Vendor Code :";
            // 
            // groupBox7
            // 
            this.groupBox7.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.groupBox7.Controls.Add(this.Page);
            this.groupBox7.Controls.Add(this.BtnPrevious);
            this.groupBox7.Controls.Add(this.BtnFirst);
            this.groupBox7.Controls.Add(this.BtnNext);
            this.groupBox7.Controls.Add(this.BtnLast);
            this.groupBox7.Controls.Add(this.BtnGo);
            this.groupBox7.Controls.Add(this.TxtPageNo);
            this.groupBox7.Controls.Add(this.lblPageDesc);
            this.groupBox7.Location = new System.Drawing.Point(28, 403);
            this.groupBox7.Name = "groupBox7";
            this.groupBox7.Size = new System.Drawing.Size(304, 41);
            this.groupBox7.TabIndex = 0;
            this.groupBox7.TabStop = false;
            // 
            // Page
            // 
            this.Page.AutoSize = true;
            this.Page.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.Page.Location = new System.Drawing.Point(179, 17);
            this.Page.Name = "Page";
            this.Page.Size = new System.Drawing.Size(11, 15);
            this.Page.TabIndex = 17;
            this.Page.Text = "l";
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnPrevious.Location = new System.Drawing.Point(12, 13);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(25, 20);
            this.BtnPrevious.TabIndex = 5;
            this.BtnPrevious.Text = "<<";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            // 
            // BtnFirst
            // 
            this.BtnFirst.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnFirst.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnFirst.Location = new System.Drawing.Point(39, 13);
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.Size = new System.Drawing.Size(25, 20);
            this.BtnFirst.TabIndex = 6;
            this.BtnFirst.Text = "<";
            this.BtnFirst.UseVisualStyleBackColor = true;
            // 
            // BtnNext
            // 
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnNext.Location = new System.Drawing.Point(67, 13);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(25, 20);
            this.BtnNext.TabIndex = 7;
            this.BtnNext.Text = ">";
            this.BtnNext.UseVisualStyleBackColor = true;
            // 
            // BtnLast
            // 
            this.BtnLast.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLast.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnLast.Location = new System.Drawing.Point(96, 13);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(25, 20);
            this.BtnLast.TabIndex = 8;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            // 
            // BtnGo
            // 
            this.BtnGo.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnGo.Location = new System.Drawing.Point(258, 12);
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.Size = new System.Drawing.Size(37, 23);
            this.BtnGo.TabIndex = 10;
            this.BtnGo.Text = "Go";
            this.BtnGo.UseVisualStyleBackColor = true;
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPageNo.Location = new System.Drawing.Point(127, 11);
            this.TxtPageNo.MaxLength = 4;
            this.TxtPageNo.Name = "TxtPageNo";
            this.TxtPageNo.Size = new System.Drawing.Size(46, 23);
            this.TxtPageNo.TabIndex = 9;
            this.TxtPageNo.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // lblPageDesc
            // 
            this.lblPageDesc.AutoSize = true;
            this.lblPageDesc.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lblPageDesc.Location = new System.Drawing.Point(137, 8);
            this.lblPageDesc.Name = "lblPageDesc";
            this.lblPageDesc.Size = new System.Drawing.Size(0, 15);
            this.lblPageDesc.TabIndex = 14;
            // 
            // CmbPageSize
            // 
            this.CmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPageSize.FormattingEnabled = true;
            this.CmbPageSize.Items.AddRange(new object[] {
            "10",
            "25",
            "50",
            "75",
            "100"});
            this.CmbPageSize.Location = new System.Drawing.Point(524, 414);
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.Size = new System.Drawing.Size(56, 23);
            this.CmbPageSize.TabIndex = 11;
            // 
            // GrdSSuppMap
            // 
            this.GrdSSuppMap.AllowFiltering = true;
            this.GrdSSuppMap.AutoResize = true;
            this.GrdSSuppMap.ColumnInfo = resources.GetString("GrdSSuppMap.ColumnInfo");
            this.GrdSSuppMap.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdSSuppMap.Location = new System.Drawing.Point(22, 91);
            this.GrdSSuppMap.MinimumSize = new System.Drawing.Size(538, 50);
            this.GrdSSuppMap.Name = "GrdSSuppMap";
            this.GrdSSuppMap.Rows.Count = 2;
            this.GrdSSuppMap.Rows.DefaultSize = 20;
            this.GrdSSuppMap.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.GrdSSuppMap.Size = new System.Drawing.Size(570, 306);
            this.GrdSSuppMap.StyleInfo = resources.GetString("GrdSSuppMap.StyleInfo");
            this.GrdSSuppMap.TabIndex = 4;
            this.GrdSSuppMap.TabStop = false;
            this.GrdSSuppMap.Click += new System.EventHandler(this.GrdSSuppMap_Click);
            this.GrdSSuppMap.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdSSuppMap_MouseClick);
            // 
            // label26
            // 
            this.label26.AutoSize = true;
            this.label26.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label26.Location = new System.Drawing.Point(458, 418);
            this.label26.Name = "label26";
            this.label26.Size = new System.Drawing.Size(63, 15);
            this.label26.TabIndex = 18;
            this.label26.Text = "Page Size :";
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Group Code";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Group Name";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 300;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "MaterialCode";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.Width = 75;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "MaterialName";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.HeaderText = "Rate";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            // 
            // dataGridViewTextBoxColumn6
            // 
            this.dataGridViewTextBoxColumn6.HeaderText = "UOM";
            this.dataGridViewTextBoxColumn6.Name = "dataGridViewTextBoxColumn6";
            // 
            // FrmUnApprovedVendorMapping
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(650, 491);
            this.Controls.Add(this.TbCtrlSuppMatMap);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.Black;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmUnApprovedVendorMapping";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "UnApproved Vendor";
            this.Load += new System.EventHandler(this.FrmUnApprovedVendorMapping_Load);
            this.TbCtrlSuppMatMap.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Grdvendordetails)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            this.groupBox7.ResumeLayout(false);
            this.groupBox7.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSSuppMap)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.TabControl TbCtrlSuppMatMap;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TabPage Edit;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSSuppMap;
        private System.Windows.Forms.GroupBox groupBox7;
        private System.Windows.Forms.Label Page;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnGo;
        private System.Windows.Forms.TextBox TxtPageNo;
        private System.Windows.Forms.Label lblPageDesc;
        private System.Windows.Forms.Label label26;
        private System.Windows.Forms.ComboBox CmbPageSize;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox1;
        public System.Windows.Forms.Label LblPartyCode;
        private System.Windows.Forms.TextBox TxtPartyName;
        public System.Windows.Forms.Label LblPartyName;
        private C1.Win.C1FlexGrid.C1FlexGrid Grdvendordetails;
        private System.Windows.Forms.TextBox TxtVendorCode;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblRowIns;
        private System.Windows.Forms.Label LblDelRow;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtCode;
        public System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button BtnShowAll;
    }
}