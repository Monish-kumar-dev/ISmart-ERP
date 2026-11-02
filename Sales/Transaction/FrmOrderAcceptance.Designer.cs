namespace SWOT_MFG
{
    partial class FrmOrderAcceptance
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOrderAcceptance));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.CmbDocmentation = new System.Windows.Forms.ComboBox();
            this.TxtApprovedBy = new System.Windows.Forms.TextBox();
            this.label11 = new System.Windows.Forms.Label();
            this.TxtReqBy = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.LblMand = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TXtPac = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.CmbFreight = new System.Windows.Forms.ComboBox();
            this.label7 = new System.Windows.Forms.Label();
            this.CmbDelivery = new System.Windows.Forms.ComboBox();
            this.LblFright = new System.Windows.Forms.Label();
            this.LblPayTerms = new System.Windows.Forms.Label();
            this.TxtPaymentTerms = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GridOrder = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtTWANo = new System.Windows.Forms.TextBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.lblman = new System.Windows.Forms.Label();
            this.ChkFabrication = new System.Windows.Forms.CheckBox();
            this.ChkDespatch = new System.Windows.Forms.CheckBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtExpDate = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtToDt = new System.Windows.Forms.TextBox();
            this.TxtFromDt = new System.Windows.Forms.TextBox();
            this.LblFromToDate = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.CmbInsp = new System.Windows.Forms.ComboBox();
            this.label73 = new System.Windows.Forms.Label();
            this.CmbdrwAp = new System.Windows.Forms.ComboBox();
            this.TxtTWADate = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtPurDate = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtPurchaseOrderNo = new System.Windows.Forms.TextBox();
            this.TxtWorkOrderDate = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtWorkOrderNo = new System.Windows.Forms.TextBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtOrderNo = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.label40 = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.FlxSOrder = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.TxtSLocationName = new System.Windows.Forms.TextBox();
            this.TxtSlocationCode = new System.Windows.Forms.TextBox();
            this.label12 = new System.Windows.Forms.Label();
            this.TxtSOrderDate = new System.Windows.Forms.TextBox();
            this.TxtSWorkOrderDate = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.BtnGet = new System.Windows.Forms.Button();
            this.TxtSWorkOrderNo = new System.Windows.Forms.TextBox();
            this.TxtSOrderNo = new System.Windows.Forms.TextBox();
            this.LblSSupplierCode = new System.Windows.Forms.Label();
            this.LblSGrnNo = new System.Windows.Forms.Label();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblTo = new System.Windows.Forms.Label();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridOrder)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSOrder)).BeginInit();
            this.groupBox4.SuspendLayout();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.Edit);
            this.tabControl1.Location = new System.Drawing.Point(0, -1);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(1135, 542);
            this.tabControl1.TabIndex = 0;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.groupBox3);
            this.Add.Controls.Add(this.groupBox2);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1127, 516);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.CmbDocmentation);
            this.groupBox3.Controls.Add(this.TxtApprovedBy);
            this.groupBox3.Controls.Add(this.label11);
            this.groupBox3.Controls.Add(this.TxtReqBy);
            this.groupBox3.Controls.Add(this.label10);
            this.groupBox3.Controls.Add(this.LblMand);
            this.groupBox3.Controls.Add(this.BtnCancel);
            this.groupBox3.Controls.Add(this.BtnSubmit);
            this.groupBox3.Controls.Add(this.TXtPac);
            this.groupBox3.Controls.Add(this.label9);
            this.groupBox3.Controls.Add(this.label8);
            this.groupBox3.Controls.Add(this.CmbFreight);
            this.groupBox3.Controls.Add(this.label7);
            this.groupBox3.Controls.Add(this.CmbDelivery);
            this.groupBox3.Controls.Add(this.LblFright);
            this.groupBox3.Controls.Add(this.LblPayTerms);
            this.groupBox3.Controls.Add(this.TxtPaymentTerms);
            this.groupBox3.Location = new System.Drawing.Point(8, 368);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(1113, 142);
            this.groupBox3.TabIndex = 2;
            this.groupBox3.TabStop = false;
            // 
            // CmbDocmentation
            // 
            this.CmbDocmentation.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbDocmentation.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbDocmentation.FormattingEnabled = true;
            this.CmbDocmentation.Items.AddRange(new object[] {
            "Select",
            "By Road",
            "By Air",
            "By Sea"});
            this.CmbDocmentation.Location = new System.Drawing.Point(852, 14);
            this.CmbDocmentation.Name = "CmbDocmentation";
            this.CmbDocmentation.Size = new System.Drawing.Size(233, 23);
            this.CmbDocmentation.TabIndex = 359;
            // 
            // TxtApprovedBy
            // 
            this.TxtApprovedBy.BackColor = System.Drawing.Color.White;
            this.TxtApprovedBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtApprovedBy.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtApprovedBy.Location = new System.Drawing.Point(852, 71);
            this.TxtApprovedBy.Name = "TxtApprovedBy";
            this.TxtApprovedBy.ReadOnly = true;
            this.TxtApprovedBy.Size = new System.Drawing.Size(237, 23);
            this.TxtApprovedBy.TabIndex = 358;
            this.TxtApprovedBy.Tag = "S Location";
            this.TxtApprovedBy.DoubleClick += new System.EventHandler(this.TxtApprovedBy_DoubleClick);
            this.TxtApprovedBy.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtApprovedBy_KeyDown);
            this.TxtApprovedBy.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtApprovedBy_KeyPress);
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label11.Cursor = System.Windows.Forms.Cursors.Default;
            this.label11.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label11.Location = new System.Drawing.Point(765, 73);
            this.label11.Name = "label11";
            this.label11.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label11.Size = new System.Drawing.Size(81, 15);
            this.label11.TabIndex = 357;
            this.label11.Text = "Approved By :";
            this.label11.TextAlign = System.Drawing.ContentAlignment.TopRight;
            // 
            // TxtReqBy
            // 
            this.TxtReqBy.BackColor = System.Drawing.Color.White;
            this.TxtReqBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtReqBy.Enabled = false;
            this.TxtReqBy.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtReqBy.Location = new System.Drawing.Point(106, 71);
            this.TxtReqBy.Name = "TxtReqBy";
            this.TxtReqBy.ReadOnly = true;
            this.TxtReqBy.Size = new System.Drawing.Size(236, 23);
            this.TxtReqBy.TabIndex = 356;
            this.TxtReqBy.Tag = "S Location";
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label10.Cursor = System.Windows.Forms.Cursors.Default;
            this.label10.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label10.Location = new System.Drawing.Point(29, 73);
            this.label10.Name = "label10";
            this.label10.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label10.Size = new System.Drawing.Size(72, 15);
            this.label10.TabIndex = 355;
            this.label10.Text = "Request By :";
            this.label10.TextAlign = System.Drawing.ContentAlignment.TopRight;
            // 
            // LblMand
            // 
            this.LblMand.AutoSize = true;
            this.LblMand.BackColor = System.Drawing.Color.Transparent;
            this.LblMand.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblMand.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMand.ForeColor = System.Drawing.Color.Blue;
            this.LblMand.Location = new System.Drawing.Point(979, 112);
            this.LblMand.Margin = new System.Windows.Forms.Padding(6, 0, 6, 0);
            this.LblMand.Name = "LblMand";
            this.LblMand.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblMand.Size = new System.Drawing.Size(109, 15);
            this.LblMand.TabIndex = 354;
            this.LblMand.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(583, 104);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 353;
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
            this.BtnSubmit.Location = new System.Drawing.Point(509, 104);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 352;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TXtPac
            // 
            this.TXtPac.BackColor = System.Drawing.Color.White;
            this.TXtPac.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TXtPac.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TXtPac.Location = new System.Drawing.Point(852, 43);
            this.TXtPac.Name = "TXtPac";
            this.TXtPac.Size = new System.Drawing.Size(236, 23);
            this.TXtPac.TabIndex = 351;
            this.TXtPac.Tag = "S Location";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label9.Cursor = System.Windows.Forms.Cursors.Default;
            this.label9.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label9.Location = new System.Drawing.Point(661, 45);
            this.label9.Name = "label9";
            this.label9.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label9.Size = new System.Drawing.Size(185, 15);
            this.label9.TabIndex = 350;
            this.label9.Text = "Packing && Painting Instructions :";
            this.label9.TextAlign = System.Drawing.ContentAlignment.TopRight;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label8.Cursor = System.Windows.Forms.Cursors.Default;
            this.label8.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label8.Location = new System.Drawing.Point(698, 17);
            this.label8.Name = "label8";
            this.label8.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label8.Size = new System.Drawing.Size(148, 15);
            this.label8.TabIndex = 96;
            this.label8.Text = "Documentation Required :";
            this.label8.TextAlign = System.Drawing.ContentAlignment.TopRight;
            // 
            // CmbFreight
            // 
            this.CmbFreight.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbFreight.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbFreight.FormattingEnabled = true;
            this.CmbFreight.Items.AddRange(new object[] {
            "Select",
            "By Road",
            "By Air",
            "By Sea"});
            this.CmbFreight.Location = new System.Drawing.Point(106, 14);
            this.CmbFreight.Name = "CmbFreight";
            this.CmbFreight.Size = new System.Drawing.Size(233, 23);
            this.CmbFreight.TabIndex = 95;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(406, 16);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(94, 15);
            this.label7.TabIndex = 93;
            this.label7.Text = "Delivery Terms :";
            // 
            // CmbDelivery
            // 
            this.CmbDelivery.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbDelivery.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbDelivery.FormattingEnabled = true;
            this.CmbDelivery.Items.AddRange(new object[] {
            "Select",
            "TO PAY",
            "PAID",
            "FOB",
            "CIF",
            "EX-WORKS",
            "ACTUAL",
            "By ours Scope",
            "By yours Scope",
            "By yours Scope at free of cost"});
            this.CmbDelivery.Location = new System.Drawing.Point(506, 14);
            this.CmbDelivery.Name = "CmbDelivery";
            this.CmbDelivery.Size = new System.Drawing.Size(136, 23);
            this.CmbDelivery.TabIndex = 91;
            // 
            // LblFright
            // 
            this.LblFright.AutoSize = true;
            this.LblFright.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFright.Location = new System.Drawing.Point(49, 16);
            this.LblFright.Name = "LblFright";
            this.LblFright.Size = new System.Drawing.Size(51, 15);
            this.LblFright.TabIndex = 92;
            this.LblFright.Text = "Freight :";
            // 
            // LblPayTerms
            // 
            this.LblPayTerms.AutoSize = true;
            this.LblPayTerms.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblPayTerms.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblPayTerms.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPayTerms.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblPayTerms.Location = new System.Drawing.Point(6, 45);
            this.LblPayTerms.Name = "LblPayTerms";
            this.LblPayTerms.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblPayTerms.Size = new System.Drawing.Size(95, 15);
            this.LblPayTerms.TabIndex = 90;
            this.LblPayTerms.Text = "Payment Terms :";
            this.LblPayTerms.TextAlign = System.Drawing.ContentAlignment.TopRight;
            // 
            // TxtPaymentTerms
            // 
            this.TxtPaymentTerms.AcceptsReturn = true;
            this.TxtPaymentTerms.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPaymentTerms.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPaymentTerms.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPaymentTerms.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPaymentTerms.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPaymentTerms.Location = new System.Drawing.Point(106, 43);
            this.TxtPaymentTerms.MaxLength = 100;
            this.TxtPaymentTerms.Name = "TxtPaymentTerms";
            this.TxtPaymentTerms.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPaymentTerms.Size = new System.Drawing.Size(536, 23);
            this.TxtPaymentTerms.TabIndex = 89;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GridOrder);
            this.groupBox2.Location = new System.Drawing.Point(5, 157);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1119, 208);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GridOrder
            // 
            this.GridOrder.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GridOrder.ColumnInfo = resources.GetString("GridOrder.ColumnInfo");
            this.GridOrder.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridOrder.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.GridOrder.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridOrder.Location = new System.Drawing.Point(6, 13);
            this.GridOrder.Name = "GridOrder";
            this.GridOrder.Rows.Count = 2;
            this.GridOrder.Rows.DefaultSize = 20;
            this.GridOrder.Size = new System.Drawing.Size(1111, 187);
            this.GridOrder.StyleInfo = resources.GetString("GridOrder.StyleInfo");
            this.GridOrder.TabIndex = 7;
            this.GridOrder.Tag = "OOOOOOOONOOOOOOOOOOO";
            this.GridOrder.DoubleClick += new System.EventHandler(this.GridOrder_DoubleClick);
            this.GridOrder.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GridOrder_KeyDown);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TxtTWANo);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.lblman);
            this.groupBox1.Controls.Add(this.ChkFabrication);
            this.groupBox1.Controls.Add(this.ChkDespatch);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtExpDate);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.TxtToDt);
            this.groupBox1.Controls.Add(this.TxtFromDt);
            this.groupBox1.Controls.Add(this.LblFromToDate);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.CmbInsp);
            this.groupBox1.Controls.Add(this.label73);
            this.groupBox1.Controls.Add(this.CmbdrwAp);
            this.groupBox1.Controls.Add(this.TxtTWADate);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.TxtPurDate);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.TxtPurchaseOrderNo);
            this.groupBox1.Controls.Add(this.TxtWorkOrderDate);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtWorkOrderNo);
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtOrderNo);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.label40);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1121, 149);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // TxtTWANo
            // 
            this.TxtTWANo.BackColor = System.Drawing.Color.White;
            this.TxtTWANo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTWANo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTWANo.Location = new System.Drawing.Point(105, 77);
            this.TxtTWANo.Name = "TxtTWANo";
            this.TxtTWANo.Size = new System.Drawing.Size(165, 23);
            this.TxtTWANo.TabIndex = 19775;
            this.TxtTWANo.Tag = "S Location";
            // 
            // DTP2
            // 
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP2.Location = new System.Drawing.Point(379, 77);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 20);
            this.DTP2.TabIndex = 19774;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // lblman
            // 
            this.lblman.AutoSize = true;
            this.lblman.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblman.ForeColor = System.Drawing.Color.Blue;
            this.lblman.Location = new System.Drawing.Point(404, 22);
            this.lblman.Name = "lblman";
            this.lblman.Size = new System.Drawing.Size(12, 15);
            this.lblman.TabIndex = 19772;
            this.lblman.Text = "*";
            this.lblman.Visible = false;
            // 
            // ChkFabrication
            // 
            this.ChkFabrication.AutoSize = true;
            this.ChkFabrication.Location = new System.Drawing.Point(428, 119);
            this.ChkFabrication.Name = "ChkFabrication";
            this.ChkFabrication.Size = new System.Drawing.Size(122, 17);
            this.ChkFabrication.TabIndex = 19771;
            this.ChkFabrication.Text = "Fabrication Included";
            this.ChkFabrication.UseVisualStyleBackColor = true;
            // 
            // ChkDespatch
            // 
            this.ChkDespatch.AutoSize = true;
            this.ChkDespatch.Location = new System.Drawing.Point(556, 119);
            this.ChkDespatch.Name = "ChkDespatch";
            this.ChkDespatch.Size = new System.Drawing.Size(123, 17);
            this.ChkDespatch.TabIndex = 19770;
            this.ChkDespatch.Text = "Despatch Clearance";
            this.ChkDespatch.UseVisualStyleBackColor = true;
            this.ChkDespatch.CheckedChanged += new System.EventHandler(this.ChkDespatch_CheckedChanged);
            // 
            // DTP1
            // 
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP1.Location = new System.Drawing.Point(1073, 77);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(17, 20);
            this.DTP1.TabIndex = 19769;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // TxtExpDate
            // 
            this.TxtExpDate.Location = new System.Drawing.Point(974, 77);
            this.TxtExpDate.Name = "TxtExpDate";
            this.TxtExpDate.Size = new System.Drawing.Size(100, 20);
            this.TxtExpDate.TabIndex = 19768;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label6.Cursor = System.Windows.Forms.Cursors.Default;
            this.label6.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label6.Location = new System.Drawing.Point(813, 79);
            this.label6.Name = "label6";
            this.label6.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label6.Size = new System.Drawing.Size(154, 15);
            this.label6.TabIndex = 19767;
            this.label6.Text = "Expected Completion Date :";
            // 
            // TxtToDt
            // 
            this.TxtToDt.AcceptsReturn = true;
            this.TxtToDt.BackColor = System.Drawing.SystemColors.Window;
            this.TxtToDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDt.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtToDt.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDt.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtToDt.Location = new System.Drawing.Point(627, 77);
            this.TxtToDt.MaxLength = 500;
            this.TxtToDt.Name = "TxtToDt";
            this.TxtToDt.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtToDt.Size = new System.Drawing.Size(85, 23);
            this.TxtToDt.TabIndex = 19765;
            this.TxtToDt.TabStop = false;
            this.TxtToDt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToDt_KeyPress);
            this.TxtToDt.Leave += new System.EventHandler(this.TxtToDt_Leave);
            // 
            // TxtFromDt
            // 
            this.TxtFromDt.AcceptsReturn = true;
            this.TxtFromDt.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFromDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDt.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtFromDt.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDt.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtFromDt.Location = new System.Drawing.Point(546, 77);
            this.TxtFromDt.MaxLength = 500;
            this.TxtFromDt.Name = "TxtFromDt";
            this.TxtFromDt.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtFromDt.Size = new System.Drawing.Size(87, 23);
            this.TxtFromDt.TabIndex = 19764;
            this.TxtFromDt.TabStop = false;
            this.TxtFromDt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDt_KeyPress);
            this.TxtFromDt.Leave += new System.EventHandler(this.TxtFromDt_Leave);
            // 
            // LblFromToDate
            // 
            this.LblFromToDate.AutoSize = true;
            this.LblFromToDate.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblFromToDate.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblFromToDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFromToDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFromToDate.Location = new System.Drawing.Point(444, 79);
            this.LblFromToDate.Name = "LblFromToDate";
            this.LblFromToDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblFromToDate.Size = new System.Drawing.Size(96, 15);
            this.LblFromToDate.TabIndex = 19766;
            this.LblFromToDate.Text = "From && To Date :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(897, 23);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(70, 15);
            this.label5.TabIndex = 19763;
            this.label5.Text = "Inspection :";
            // 
            // CmbInsp
            // 
            this.CmbInsp.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbInsp.FormattingEnabled = true;
            this.CmbInsp.Items.AddRange(new object[] {
            "Third Party",
            "Customer",
            "Internal",
            "None"});
            this.CmbInsp.Location = new System.Drawing.Point(973, 21);
            this.CmbInsp.Name = "CmbInsp";
            this.CmbInsp.Size = new System.Drawing.Size(121, 21);
            this.CmbInsp.TabIndex = 19762;
            this.CmbInsp.Tag = "S Drawing Approval";
            // 
            // label73
            // 
            this.label73.AutoSize = true;
            this.label73.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label73.Location = new System.Drawing.Point(857, 52);
            this.label73.Name = "label73";
            this.label73.Size = new System.Drawing.Size(112, 15);
            this.label73.TabIndex = 19761;
            this.label73.Text = "Drawing Approval :";
            // 
            // CmbdrwAp
            // 
            this.CmbdrwAp.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbdrwAp.FormattingEnabled = true;
            this.CmbdrwAp.Items.AddRange(new object[] {
            "YES",
            "NO"});
            this.CmbdrwAp.Location = new System.Drawing.Point(973, 50);
            this.CmbdrwAp.Name = "CmbdrwAp";
            this.CmbdrwAp.Size = new System.Drawing.Size(121, 21);
            this.CmbdrwAp.TabIndex = 19760;
            this.CmbdrwAp.Tag = "S Drawing Approval";
            // 
            // TxtTWADate
            // 
            this.TxtTWADate.BackColor = System.Drawing.Color.LightGray;
            this.TxtTWADate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTWADate.Enabled = false;
            this.TxtTWADate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTWADate.Location = new System.Drawing.Point(268, 77);
            this.TxtTWADate.Name = "TxtTWADate";
            this.TxtTWADate.ReadOnly = true;
            this.TxtTWADate.Size = new System.Drawing.Size(112, 23);
            this.TxtTWADate.TabIndex = 349;
            this.TxtTWADate.TabStop = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(44, 79);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(55, 15);
            this.label4.TabIndex = 350;
            this.label4.Text = "TWA No :";
            // 
            // TxtPurDate
            // 
            this.TxtPurDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtPurDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPurDate.Enabled = false;
            this.TxtPurDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPurDate.Location = new System.Drawing.Point(728, 48);
            this.TxtPurDate.Name = "TxtPurDate";
            this.TxtPurDate.ReadOnly = true;
            this.TxtPurDate.Size = new System.Drawing.Size(110, 23);
            this.TxtPurDate.TabIndex = 346;
            this.TxtPurDate.TabStop = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(425, 52);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(114, 15);
            this.label3.TabIndex = 347;
            this.label3.Text = "PurchaseOrder No :";
            // 
            // TxtPurchaseOrderNo
            // 
            this.TxtPurchaseOrderNo.BackColor = System.Drawing.Color.White;
            this.TxtPurchaseOrderNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPurchaseOrderNo.Enabled = false;
            this.TxtPurchaseOrderNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPurchaseOrderNo.Location = new System.Drawing.Point(546, 48);
            this.TxtPurchaseOrderNo.Name = "TxtPurchaseOrderNo";
            this.TxtPurchaseOrderNo.ReadOnly = true;
            this.TxtPurchaseOrderNo.Size = new System.Drawing.Size(183, 23);
            this.TxtPurchaseOrderNo.TabIndex = 345;
            this.TxtPurchaseOrderNo.Tag = "S Location";
            // 
            // TxtWorkOrderDate
            // 
            this.TxtWorkOrderDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtWorkOrderDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtWorkOrderDate.Enabled = false;
            this.TxtWorkOrderDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtWorkOrderDate.Location = new System.Drawing.Point(728, 21);
            this.TxtWorkOrderDate.Name = "TxtWorkOrderDate";
            this.TxtWorkOrderDate.ReadOnly = true;
            this.TxtWorkOrderDate.Size = new System.Drawing.Size(110, 23);
            this.TxtWorkOrderDate.TabIndex = 343;
            this.TxtWorkOrderDate.TabStop = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(448, 25);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(92, 15);
            this.label2.TabIndex = 344;
            this.label2.Text = "WorkOrder No :";
            // 
            // TxtWorkOrderNo
            // 
            this.TxtWorkOrderNo.BackColor = System.Drawing.Color.White;
            this.TxtWorkOrderNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtWorkOrderNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtWorkOrderNo.Location = new System.Drawing.Point(546, 21);
            this.TxtWorkOrderNo.Name = "TxtWorkOrderNo";
            this.TxtWorkOrderNo.ReadOnly = true;
            this.TxtWorkOrderNo.Size = new System.Drawing.Size(183, 23);
            this.TxtWorkOrderNo.TabIndex = 342;
            this.TxtWorkOrderNo.Tag = "S Location";
            this.TxtWorkOrderNo.DoubleClick += new System.EventHandler(this.TxtWorkOrderNo_DoubleClick);
            this.TxtWorkOrderNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtWorkOrderNo_KeyDown);
            this.TxtWorkOrderNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtWorkOrderNo_KeyPress);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Enabled = false;
            this.TxtAccYear.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.Location = new System.Drawing.Point(268, 50);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.Size = new System.Drawing.Size(130, 23);
            this.TxtAccYear.TabIndex = 340;
            this.TxtAccYear.TabStop = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(37, 52);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(63, 15);
            this.label1.TabIndex = 341;
            this.label1.Text = "Order No :";
            // 
            // TxtOrderNo
            // 
            this.TxtOrderNo.BackColor = System.Drawing.Color.White;
            this.TxtOrderNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOrderNo.Enabled = false;
            this.TxtOrderNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOrderNo.Location = new System.Drawing.Point(106, 50);
            this.TxtOrderNo.Name = "TxtOrderNo";
            this.TxtOrderNo.ReadOnly = true;
            this.TxtOrderNo.Size = new System.Drawing.Size(164, 23);
            this.TxtOrderNo.TabIndex = 339;
            this.TxtOrderNo.Tag = "S Location";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(198, 21);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(200, 23);
            this.TxtLocationName.TabIndex = 337;
            this.TxtLocationName.TabStop = false;
            // 
            // label40
            // 
            this.label40.AutoSize = true;
            this.label40.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label40.Location = new System.Drawing.Point(44, 25);
            this.label40.Name = "label40";
            this.label40.Size = new System.Drawing.Size(59, 15);
            this.label40.TabIndex = 338;
            this.label40.Text = "Location :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(106, 21);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(93, 23);
            this.TxtLocationCode.TabIndex = 336;
            this.TxtLocationCode.Tag = "S Location";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.FlxSOrder);
            this.Edit.Controls.Add(this.groupBox4);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1127, 516);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // FlxSOrder
            // 
            this.FlxSOrder.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Rows;
            this.FlxSOrder.AutoGenerateColumns = false;
            this.FlxSOrder.ColumnInfo = resources.GetString("FlxSOrder.ColumnInfo");
            this.FlxSOrder.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxSOrder.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSOrder.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSOrder.Location = new System.Drawing.Point(57, 98);
            this.FlxSOrder.Name = "FlxSOrder";
            this.FlxSOrder.Rows.Count = 2;
            this.FlxSOrder.Rows.DefaultSize = 20;
            this.FlxSOrder.Size = new System.Drawing.Size(1049, 392);
            this.FlxSOrder.StyleInfo = resources.GetString("FlxSOrder.StyleInfo");
            this.FlxSOrder.TabIndex = 12;
            this.FlxSOrder.Tag = "";
            this.FlxSOrder.Click += new System.EventHandler(this.FlxSOrder_Click);
            // 
            // groupBox4
            // 
            this.groupBox4.Controls.Add(this.TxtSLocationName);
            this.groupBox4.Controls.Add(this.TxtSlocationCode);
            this.groupBox4.Controls.Add(this.label12);
            this.groupBox4.Controls.Add(this.TxtSOrderDate);
            this.groupBox4.Controls.Add(this.TxtSWorkOrderDate);
            this.groupBox4.Controls.Add(this.BtnShowAll);
            this.groupBox4.Controls.Add(this.BtnGet);
            this.groupBox4.Controls.Add(this.TxtSWorkOrderNo);
            this.groupBox4.Controls.Add(this.TxtSOrderNo);
            this.groupBox4.Controls.Add(this.LblSSupplierCode);
            this.groupBox4.Controls.Add(this.LblSGrnNo);
            this.groupBox4.Controls.Add(this.DTP6);
            this.groupBox4.Controls.Add(this.DTP5);
            this.groupBox4.Controls.Add(this.LblFrom);
            this.groupBox4.Controls.Add(this.LblTo);
            this.groupBox4.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox4.Location = new System.Drawing.Point(3, 3);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(1121, 76);
            this.groupBox4.TabIndex = 1;
            this.groupBox4.TabStop = false;
            // 
            // TxtSLocationName
            // 
            this.TxtSLocationName.Location = new System.Drawing.Point(228, 16);
            this.TxtSLocationName.Name = "TxtSLocationName";
            this.TxtSLocationName.Size = new System.Drawing.Size(161, 20);
            this.TxtSLocationName.TabIndex = 19750;
            // 
            // TxtSlocationCode
            // 
            this.TxtSlocationCode.Location = new System.Drawing.Point(150, 16);
            this.TxtSlocationCode.Name = "TxtSlocationCode";
            this.TxtSlocationCode.Size = new System.Drawing.Size(79, 20);
            this.TxtSlocationCode.TabIndex = 19749;
            this.TxtSlocationCode.DoubleClick += new System.EventHandler(this.TxtSlocationCode_DoubleClick);
            this.TxtSlocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSlocationCode_KeyDown);
            this.TxtSlocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSlocationCode_KeyPress);
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.Location = new System.Drawing.Point(84, 18);
            this.label12.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(59, 15);
            this.label12.TabIndex = 19748;
            this.label12.Text = "Location :";
            // 
            // TxtSOrderDate
            // 
            this.TxtSOrderDate.Location = new System.Drawing.Point(632, 15);
            this.TxtSOrderDate.Name = "TxtSOrderDate";
            this.TxtSOrderDate.Size = new System.Drawing.Size(88, 20);
            this.TxtSOrderDate.TabIndex = 19747;
            // 
            // TxtSWorkOrderDate
            // 
            this.TxtSWorkOrderDate.Location = new System.Drawing.Point(301, 41);
            this.TxtSWorkOrderDate.Name = "TxtSWorkOrderDate";
            this.TxtSWorkOrderDate.Size = new System.Drawing.Size(88, 20);
            this.TxtSWorkOrderDate.TabIndex = 19746;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(983, 15);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(97, 34);
            this.BtnShowAll.TabIndex = 415;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(902, 16);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(71, 34);
            this.BtnGet.TabIndex = 416;
            this.BtnGet.Text = "&Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // TxtSWorkOrderNo
            // 
            this.TxtSWorkOrderNo.Location = new System.Drawing.Point(150, 41);
            this.TxtSWorkOrderNo.Name = "TxtSWorkOrderNo";
            this.TxtSWorkOrderNo.Size = new System.Drawing.Size(152, 20);
            this.TxtSWorkOrderNo.TabIndex = 19745;
            this.TxtSWorkOrderNo.DoubleClick += new System.EventHandler(this.TxtSWorkOrderNo_DoubleClick);
            this.TxtSWorkOrderNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSWorkOrderNo_KeyDown);
            this.TxtSWorkOrderNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSWorkOrderNo_KeyPress);
            // 
            // TxtSOrderNo
            // 
            this.TxtSOrderNo.Location = new System.Drawing.Point(481, 15);
            this.TxtSOrderNo.Name = "TxtSOrderNo";
            this.TxtSOrderNo.Size = new System.Drawing.Size(152, 20);
            this.TxtSOrderNo.TabIndex = 19744;
            this.TxtSOrderNo.DoubleClick += new System.EventHandler(this.TxtSOrderNo_DoubleClick);
            this.TxtSOrderNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSOrderNo_KeyDown);
            this.TxtSOrderNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSOrderNo_KeyPress);
            // 
            // LblSSupplierCode
            // 
            this.LblSSupplierCode.AutoSize = true;
            this.LblSSupplierCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSSupplierCode.Location = new System.Drawing.Point(51, 43);
            this.LblSSupplierCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSSupplierCode.Name = "LblSSupplierCode";
            this.LblSSupplierCode.Size = new System.Drawing.Size(92, 15);
            this.LblSSupplierCode.TabIndex = 418;
            this.LblSSupplierCode.Text = "WorkOrder No :";
            // 
            // LblSGrnNo
            // 
            this.LblSGrnNo.AutoSize = true;
            this.LblSGrnNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSGrnNo.Location = new System.Drawing.Point(411, 16);
            this.LblSGrnNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSGrnNo.Name = "LblSGrnNo";
            this.LblSGrnNo.Size = new System.Drawing.Size(63, 15);
            this.LblSGrnNo.TabIndex = 417;
            this.LblSGrnNo.Text = "Order No :";
            // 
            // DTP6
            // 
            this.DTP6.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP6.Location = new System.Drawing.Point(790, 43);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(79, 20);
            this.DTP6.TabIndex = 414;
            // 
            // DTP5
            // 
            this.DTP5.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP5.Location = new System.Drawing.Point(790, 12);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(79, 20);
            this.DTP5.TabIndex = 413;
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(726, 16);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(57, 15);
            this.LblFrom.TabIndex = 411;
            this.LblFrom.Text = "From Dt :";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(741, 45);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(42, 15);
            this.LblTo.TabIndex = 412;
            this.LblTo.Text = "To Dt :";
            // 
            // FrmOrderAcceptance
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1138, 542);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOrderAcceptance";
            this.Text = "Order Acceptance";
            this.Load += new System.EventHandler(this.FrmOrderAcceptance_Load);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GridOrder)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.Edit.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxSOrder)).EndInit();
            this.groupBox4.ResumeLayout(false);
            this.groupBox4.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtWorkOrderDate;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtWorkOrderNo;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtOrderNo;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label label40;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.TextBox TxtPurDate;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtPurchaseOrderNo;
        private System.Windows.Forms.TextBox TxtTWADate;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label73;
        private System.Windows.Forms.ComboBox CmbdrwAp;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.ComboBox CmbInsp;
        public System.Windows.Forms.TextBox TxtToDt;
        public System.Windows.Forms.TextBox TxtFromDt;
        public System.Windows.Forms.Label LblFromToDate;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtExpDate;
        public System.Windows.Forms.Label label6;
        private System.Windows.Forms.CheckBox ChkFabrication;
        private System.Windows.Forms.CheckBox ChkDespatch;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.C1FlexGrid GridOrder;
        private System.Windows.Forms.GroupBox groupBox3;
        public System.Windows.Forms.Label LblPayTerms;
        public System.Windows.Forms.TextBox TxtPaymentTerms;
        private System.Windows.Forms.ComboBox CmbDelivery;
        private System.Windows.Forms.Label LblFright;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.ComboBox CmbFreight;
        private System.Windows.Forms.TextBox TXtPac;
        public System.Windows.Forms.Label label9;
        public System.Windows.Forms.Label label8;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        public System.Windows.Forms.Label LblMand;
        private System.Windows.Forms.TextBox TxtReqBy;
        public System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label lblman;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.TextBox TxtApprovedBy;
        public System.Windows.Forms.Label label11;
        private System.Windows.Forms.GroupBox groupBox4;
        private System.Windows.Forms.TextBox TxtSOrderDate;
        private System.Windows.Forms.TextBox TxtSWorkOrderDate;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.TextBox TxtSWorkOrderNo;
        private System.Windows.Forms.TextBox TxtSOrderNo;
        private System.Windows.Forms.Label LblSSupplierCode;
        private System.Windows.Forms.Label LblSGrnNo;
        private System.Windows.Forms.DateTimePicker DTP6;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblTo;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxSOrder;
        private System.Windows.Forms.TextBox TxtSLocationName;
        private System.Windows.Forms.TextBox TxtSlocationCode;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.ComboBox CmbDocmentation;
        private System.Windows.Forms.TextBox TxtTWANo;
    }
}