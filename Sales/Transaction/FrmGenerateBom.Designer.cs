namespace SWOT_MFG
{
    partial class FrmGenerateBom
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmGenerateBom));
            this.TabCtrlItemMasterTemp = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblS5 = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.txtRevDt = new System.Windows.Forms.TextBox();
            this.LblRevDate = new System.Windows.Forms.Label();
            this.txtRevisionReason = new System.Windows.Forms.TextBox();
            this.lblRevReason = new System.Windows.Forms.Label();
            this.LblRevNo = new System.Windows.Forms.Label();
            this.txtCustRev = new System.Windows.Forms.TextBox();
            this.ChkRev = new System.Windows.Forms.CheckBox();
            this.BtnProcessEdit = new System.Windows.Forms.Button();
            this.TxtWoNoS = new System.Windows.Forms.TextBox();
            this.CmbTypeS = new System.Windows.Forms.ComboBox();
            this.label15 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.label14 = new System.Windows.Forms.Label();
            this.GrdItemMasterTemp = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.label10 = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.TxtAcccyr = new System.Windows.Forms.TextBox();
            this.lblmantory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Btn1Cancel = new System.Windows.Forms.Button();
            this.DtpSI = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtHunSINo = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.button1 = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.GrdGenBomE = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.lblEdit = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtEditItemCode = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();
            this.TabCtrlItemMasterTemp.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdItemMasterTemp)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGenBomE)).BeginInit();
            this.SuspendLayout();
            // 
            // TabCtrlItemMasterTemp
            // 
            this.TabCtrlItemMasterTemp.Controls.Add(this.Add);
            this.TabCtrlItemMasterTemp.Controls.Add(this.Edit);
            this.TabCtrlItemMasterTemp.Location = new System.Drawing.Point(2, 0);
            this.TabCtrlItemMasterTemp.Name = "TabCtrlItemMasterTemp";
            this.TabCtrlItemMasterTemp.SelectedIndex = 0;
            this.TabCtrlItemMasterTemp.Size = new System.Drawing.Size(1179, 513);
            this.TabCtrlItemMasterTemp.TabIndex = 0;
            this.TabCtrlItemMasterTemp.SelectedIndexChanged += new System.EventHandler(this.TabCtrlItemMasterTemp_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.LblS5);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.txtRevDt);
            this.Add.Controls.Add(this.LblRevDate);
            this.Add.Controls.Add(this.txtRevisionReason);
            this.Add.Controls.Add(this.lblRevReason);
            this.Add.Controls.Add(this.LblRevNo);
            this.Add.Controls.Add(this.txtCustRev);
            this.Add.Controls.Add(this.ChkRev);
            this.Add.Controls.Add(this.BtnProcessEdit);
            this.Add.Controls.Add(this.TxtWoNoS);
            this.Add.Controls.Add(this.CmbTypeS);
            this.Add.Controls.Add(this.label15);
            this.Add.Controls.Add(this.label7);
            this.Add.Controls.Add(this.TxtItemCode);
            this.Add.Controls.Add(this.label14);
            this.Add.Controls.Add(this.GrdItemMasterTemp);
            this.Add.Controls.Add(this.TxtLocName);
            this.Add.Controls.Add(this.label9);
            this.Add.Controls.Add(this.label10);
            this.Add.Controls.Add(this.label12);
            this.Add.Controls.Add(this.TxtLocCode);
            this.Add.Controls.Add(this.TxtAcccyr);
            this.Add.Controls.Add(this.lblmantory);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.Btn1Cancel);
            this.Add.Controls.Add(this.DtpSI);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.TxtHunSINo);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1171, 487);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // LblS5
            // 
            this.LblS5.AutoSize = true;
            this.LblS5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS5.ForeColor = System.Drawing.Color.Blue;
            this.LblS5.Location = new System.Drawing.Point(862, 81);
            this.LblS5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS5.Name = "LblS5";
            this.LblS5.Size = new System.Drawing.Size(12, 15);
            this.LblS5.TabIndex = 19681;
            this.LblS5.Text = "*";
            this.LblS5.Visible = false;
            // 
            // DTP1
            // 
            this.DTP1.Enabled = false;
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(843, 78);
            this.DTP1.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 19679;
            this.DTP1.Value = new System.DateTime(2011, 10, 21, 0, 0, 0, 0);
            this.DTP1.Visible = false;
            // 
            // txtRevDt
            // 
            this.txtRevDt.BackColor = System.Drawing.Color.LightGray;
            this.txtRevDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRevDt.Enabled = false;
            this.txtRevDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRevDt.Location = new System.Drawing.Point(756, 78);
            this.txtRevDt.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.txtRevDt.Name = "txtRevDt";
            this.txtRevDt.Size = new System.Drawing.Size(88, 21);
            this.txtRevDt.TabIndex = 19678;
            this.txtRevDt.Visible = false;
            // 
            // LblRevDate
            // 
            this.LblRevDate.AutoSize = true;
            this.LblRevDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRevDate.Location = new System.Drawing.Point(659, 78);
            this.LblRevDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblRevDate.Name = "LblRevDate";
            this.LblRevDate.Size = new System.Drawing.Size(89, 15);
            this.LblRevDate.TabIndex = 19680;
            this.LblRevDate.Text = "Revision Date :";
            this.LblRevDate.Visible = false;
            // 
            // txtRevisionReason
            // 
            this.txtRevisionReason.BackColor = System.Drawing.Color.White;
            this.txtRevisionReason.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRevisionReason.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRevisionReason.Location = new System.Drawing.Point(753, 37);
            this.txtRevisionReason.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.txtRevisionReason.Multiline = true;
            this.txtRevisionReason.Name = "txtRevisionReason";
            this.txtRevisionReason.Size = new System.Drawing.Size(196, 32);
            this.txtRevisionReason.TabIndex = 19677;
            this.txtRevisionReason.Visible = false;
            // 
            // lblRevReason
            // 
            this.lblRevReason.AutoSize = true;
            this.lblRevReason.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblRevReason.Location = new System.Drawing.Point(640, 36);
            this.lblRevReason.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblRevReason.Name = "lblRevReason";
            this.lblRevReason.Size = new System.Drawing.Size(109, 15);
            this.lblRevReason.TabIndex = 19675;
            this.lblRevReason.Text = " Revision Reason :";
            this.lblRevReason.Visible = false;
            // 
            // LblRevNo
            // 
            this.LblRevNo.AutoSize = true;
            this.LblRevNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRevNo.Location = new System.Drawing.Point(667, 13);
            this.LblRevNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblRevNo.Name = "LblRevNo";
            this.LblRevNo.Size = new System.Drawing.Size(82, 15);
            this.LblRevNo.TabIndex = 19674;
            this.LblRevNo.Text = " Revision No :";
            this.LblRevNo.Visible = false;
            // 
            // txtCustRev
            // 
            this.txtCustRev.BackColor = System.Drawing.Color.White;
            this.txtCustRev.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtCustRev.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtCustRev.Location = new System.Drawing.Point(753, 10);
            this.txtCustRev.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.txtCustRev.Name = "txtCustRev";
            this.txtCustRev.Size = new System.Drawing.Size(110, 21);
            this.txtCustRev.TabIndex = 19676;
            this.txtCustRev.Visible = false;
            // 
            // ChkRev
            // 
            this.ChkRev.AutoSize = true;
            this.ChkRev.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkRev.Location = new System.Drawing.Point(867, 11);
            this.ChkRev.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.ChkRev.Name = "ChkRev";
            this.ChkRev.Size = new System.Drawing.Size(73, 19);
            this.ChkRev.TabIndex = 19673;
            this.ChkRev.Text = "Revision";
            this.ChkRev.UseVisualStyleBackColor = true;
            this.ChkRev.Visible = false;
            this.ChkRev.CheckedChanged += new System.EventHandler(this.ChkRev_CheckedChanged);
            // 
            // BtnProcessEdit
            // 
            this.BtnProcessEdit.BackColor = System.Drawing.Color.White;
            this.BtnProcessEdit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcessEdit.BackgroundImage")));
            this.BtnProcessEdit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcessEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcessEdit.ForeColor = System.Drawing.Color.White;
            this.BtnProcessEdit.Location = new System.Drawing.Point(457, 67);
            this.BtnProcessEdit.Name = "BtnProcessEdit";
            this.BtnProcessEdit.Size = new System.Drawing.Size(116, 36);
            this.BtnProcessEdit.TabIndex = 6719;
            this.BtnProcessEdit.Text = "Rev Process";
            this.BtnProcessEdit.UseVisualStyleBackColor = false;
            this.BtnProcessEdit.Visible = false;
            this.BtnProcessEdit.Click += new System.EventHandler(this.BtnProcessEdit_Click);
            // 
            // TxtWoNoS
            // 
            this.TxtWoNoS.BackColor = System.Drawing.Color.White;
            this.TxtWoNoS.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtWoNoS.Enabled = false;
            this.TxtWoNoS.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtWoNoS.Location = new System.Drawing.Point(1088, 15);
            this.TxtWoNoS.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.TxtWoNoS.MaxLength = 50;
            this.TxtWoNoS.Name = "TxtWoNoS";
            this.TxtWoNoS.Size = new System.Drawing.Size(47, 21);
            this.TxtWoNoS.TabIndex = 6718;
            this.TxtWoNoS.Tag = "";
            this.TxtWoNoS.Visible = false;
            // 
            // CmbTypeS
            // 
            this.CmbTypeS.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbTypeS.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbTypeS.FormattingEnabled = true;
            this.CmbTypeS.Items.AddRange(new object[] {
            "Work Order",
            "Enquiry"});
            this.CmbTypeS.Location = new System.Drawing.Point(155, 64);
            this.CmbTypeS.Name = "CmbTypeS";
            this.CmbTypeS.Size = new System.Drawing.Size(271, 23);
            this.CmbTypeS.TabIndex = 6717;
            this.CmbTypeS.TabStop = false;
            this.CmbTypeS.Tag = "";
            this.CmbTypeS.SelectedIndexChanged += new System.EventHandler(this.CmbTypeS_SelectedIndexChanged);
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.Location = new System.Drawing.Point(109, 67);
            this.label15.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(42, 15);
            this.label15.TabIndex = 6716;
            this.label15.Text = "Type  :";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(82, 95);
            this.label7.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(69, 15);
            this.label7.TabIndex = 6715;
            this.label7.Text = "Item Code :";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(155, 91);
            this.TxtItemCode.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.TxtItemCode.MaxLength = 50;
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.Size = new System.Drawing.Size(271, 21);
            this.TxtItemCode.TabIndex = 6714;
            this.TxtItemCode.Tag = "";
            this.TxtItemCode.TextChanged += new System.EventHandler(this.TxtItemCode_TextChanged);
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick_1);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.Location = new System.Drawing.Point(1085, 17);
            this.label14.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(50, 15);
            this.label14.TabIndex = 6713;
            this.label14.Text = "Wo No :";
            this.label14.Visible = false;
            // 
            // GrdItemMasterTemp
            // 
            this.GrdItemMasterTemp.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdItemMasterTemp.AutoClipboard = true;
            this.GrdItemMasterTemp.AutoResize = true;
            this.GrdItemMasterTemp.ColumnInfo = resources.GetString("GrdItemMasterTemp.ColumnInfo");
            this.GrdItemMasterTemp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdItemMasterTemp.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdItemMasterTemp.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.GrdItemMasterTemp.Location = new System.Drawing.Point(6, 120);
            this.GrdItemMasterTemp.Name = "GrdItemMasterTemp";
            this.GrdItemMasterTemp.Rows.Count = 2;
            this.GrdItemMasterTemp.Rows.DefaultSize = 20;
            this.GrdItemMasterTemp.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.GrdItemMasterTemp.Size = new System.Drawing.Size(1159, 307);
            this.GrdItemMasterTemp.StyleInfo = resources.GetString("GrdItemMasterTemp.StyleInfo");
            this.GrdItemMasterTemp.TabIndex = 461;
            this.GrdItemMasterTemp.Tag = "";
            this.GrdItemMasterTemp.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdItemMasterTemp_KeyDown);
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.White;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocName.Location = new System.Drawing.Point(252, 12);
            this.TxtLocName.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.TxtLocName.MaxLength = 50;
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.Size = new System.Drawing.Size(253, 21);
            this.TxtLocName.TabIndex = 460;
            this.TxtLocName.Tag = "";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Blue;
            this.label9.Location = new System.Drawing.Point(517, 13);
            this.label9.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(56, 15);
            this.label9.TabIndex = 459;
            this.label9.Text = "Press F1 ";
            this.label9.Visible = false;
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.Blue;
            this.label10.Location = new System.Drawing.Point(503, 14);
            this.label10.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(13, 15);
            this.label10.TabIndex = 458;
            this.label10.Text = "*";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.Location = new System.Drawing.Point(59, 15);
            this.label12.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(92, 15);
            this.label12.TabIndex = 456;
            this.label12.Text = "Location Code :";
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.Color.White;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.Location = new System.Drawing.Point(155, 12);
            this.TxtLocCode.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.TxtLocCode.MaxLength = 50;
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.Size = new System.Drawing.Size(107, 21);
            this.TxtLocCode.TabIndex = 1;
            this.TxtLocCode.Tag = "S Location Code";
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            // 
            // TxtAcccyr
            // 
            this.TxtAcccyr.BackColor = System.Drawing.Color.White;
            this.TxtAcccyr.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAcccyr.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAcccyr.Location = new System.Drawing.Point(252, 39);
            this.TxtAcccyr.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAcccyr.Name = "TxtAcccyr";
            this.TxtAcccyr.Size = new System.Drawing.Size(107, 21);
            this.TxtAcccyr.TabIndex = 445;
            this.TxtAcccyr.Tag = "";
            // 
            // lblmantory
            // 
            this.lblmantory.AutoSize = true;
            this.lblmantory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblmantory.ForeColor = System.Drawing.Color.Blue;
            this.lblmantory.Location = new System.Drawing.Point(711, 444);
            this.lblmantory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblmantory.Name = "lblmantory";
            this.lblmantory.Size = new System.Drawing.Size(109, 15);
            this.lblmantory.TabIndex = 444;
            this.lblmantory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(507, 436);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(90, 32);
            this.BtnSubmit.TabIndex = 442;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // Btn1Cancel
            // 
            this.Btn1Cancel.BackColor = System.Drawing.Color.White;
            this.Btn1Cancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btn1Cancel.BackgroundImage")));
            this.Btn1Cancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btn1Cancel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btn1Cancel.ForeColor = System.Drawing.Color.White;
            this.Btn1Cancel.Location = new System.Drawing.Point(597, 435);
            this.Btn1Cancel.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.Btn1Cancel.Name = "Btn1Cancel";
            this.Btn1Cancel.Size = new System.Drawing.Size(90, 32);
            this.Btn1Cancel.TabIndex = 443;
            this.Btn1Cancel.Text = "&Cancel";
            this.Btn1Cancel.UseVisualStyleBackColor = false;
            this.Btn1Cancel.Click += new System.EventHandler(this.Btn1Cancel_Click);
            // 
            // DtpSI
            // 
            this.DtpSI.Enabled = false;
            this.DtpSI.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DtpSI.Location = new System.Drawing.Point(436, 41);
            this.DtpSI.Name = "DtpSI";
            this.DtpSI.Size = new System.Drawing.Size(107, 20);
            this.DtpSI.TabIndex = 434;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(365, 43);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(68, 15);
            this.label1.TabIndex = 429;
            this.label1.Text = "Bom Date :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(91, 43);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(60, 15);
            this.label2.TabIndex = 427;
            this.label2.Text = "BOM No :";
            // 
            // TxtHunSINo
            // 
            this.TxtHunSINo.BackColor = System.Drawing.Color.White;
            this.TxtHunSINo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtHunSINo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtHunSINo.Location = new System.Drawing.Point(155, 39);
            this.TxtHunSINo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtHunSINo.Name = "TxtHunSINo";
            this.TxtHunSINo.ReadOnly = true;
            this.TxtHunSINo.Size = new System.Drawing.Size(97, 21);
            this.TxtHunSINo.TabIndex = 426;
            this.TxtHunSINo.Tag = "";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.button1);
            this.Edit.Controls.Add(this.label3);
            this.Edit.Controls.Add(this.GrdGenBomE);
            this.Edit.Controls.Add(this.lblEdit);
            this.Edit.Controls.Add(this.label6);
            this.Edit.Controls.Add(this.TxtEditItemCode);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1171, 487);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(686, 19);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 6672;
            this.button1.Text = "&Get";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label3.Location = new System.Drawing.Point(353, 27);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(63, 15);
            this.label3.TabIndex = 449;
            this.label3.Text = "Item Code";
            // 
            // GrdGenBomE
            // 
            this.GrdGenBomE.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdGenBomE.AutoGenerateColumns = false;
            this.GrdGenBomE.ColumnInfo = resources.GetString("GrdGenBomE.ColumnInfo");
            this.GrdGenBomE.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdGenBomE.Location = new System.Drawing.Point(219, 65);
            this.GrdGenBomE.Name = "GrdGenBomE";
            this.GrdGenBomE.Rows.Count = 2;
            this.GrdGenBomE.Rows.DefaultSize = 20;
            this.GrdGenBomE.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.RowRange;
            this.GrdGenBomE.Size = new System.Drawing.Size(744, 337);
            this.GrdGenBomE.TabIndex = 448;
            this.GrdGenBomE.TabStop = false;
            this.GrdGenBomE.Click += new System.EventHandler(this.GrdGenBomE_Click);
            this.GrdGenBomE.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdSHun_MouseClick);
            // 
            // lblEdit
            // 
            this.lblEdit.AutoSize = true;
            this.lblEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lblEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblEdit.ForeColor = System.Drawing.Color.Blue;
            this.lblEdit.Location = new System.Drawing.Point(370, 32);
            this.lblEdit.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblEdit.Name = "lblEdit";
            this.lblEdit.Size = new System.Drawing.Size(0, 15);
            this.lblEdit.TabIndex = 430;
            this.lblEdit.Visible = false;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(73, 31);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(0, 15);
            this.label6.TabIndex = 429;
            // 
            // TxtEditItemCode
            // 
            this.TxtEditItemCode.BackColor = System.Drawing.Color.White;
            this.TxtEditItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEditItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEditItemCode.Location = new System.Drawing.Point(420, 24);
            this.TxtEditItemCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEditItemCode.Name = "TxtEditItemCode";
            this.TxtEditItemCode.Size = new System.Drawing.Size(242, 21);
            this.TxtEditItemCode.TabIndex = 428;
            this.TxtEditItemCode.Tag = "";
            this.TxtEditItemCode.TextChanged += new System.EventHandler(this.TxtSSIno_TextChanged);
            this.TxtEditItemCode.DoubleClick += new System.EventHandler(this.TxtSSIno_DoubleClick);
            this.TxtEditItemCode.Enter += new System.EventHandler(this.TxtSSIno_Enter);
            this.TxtEditItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSSIno_KeyDown);
            this.TxtEditItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSSIno_KeyPress);
            this.TxtEditItemCode.Leave += new System.EventHandler(this.TxtSSIno_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold);
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(769, 19);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 446;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // openFileDialog1
            // 
            this.openFileDialog1.FileName = "openFileDialog1";
            // 
            // FrmGenerateBom
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.AutoValidate = System.Windows.Forms.AutoValidate.Disable;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1184, 508);
            this.Controls.Add(this.TabCtrlItemMasterTemp);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmGenerateBom";
            this.Tag = "Generate BOM";
            this.Text = "Generate BOM";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmGenerateBom_FormClosing);
            this.Load += new System.EventHandler(this.FrmHundiGrnEntry_Load);
            this.TabCtrlItemMasterTemp.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdItemMasterTemp)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGenBomE)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TabCtrlItemMasterTemp;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label label2;
        public System.Windows.Forms.TextBox TxtHunSINo;
        private System.Windows.Forms.DateTimePicker DtpSI;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.OpenFileDialog openFileDialog1;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label label3;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdGenBomE;
        private System.Windows.Forms.Label lblEdit;
        private System.Windows.Forms.Label label6;
        public System.Windows.Forms.TextBox TxtEditItemCode;
        private System.Windows.Forms.Button BtnShowAll;
        public System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label label12;
        public System.Windows.Forms.TextBox TxtLocCode;
        public System.Windows.Forms.TextBox TxtAcccyr;
        private System.Windows.Forms.Label lblmantory;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button Btn1Cancel;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdItemMasterTemp;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.Label label7;
        public System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.ComboBox CmbTypeS;
        private System.Windows.Forms.Label label15;
        public System.Windows.Forms.TextBox TxtWoNoS;
        private System.Windows.Forms.Button BtnProcessEdit;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Label LblS5;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox txtRevDt;
        private System.Windows.Forms.Label LblRevDate;
        private System.Windows.Forms.TextBox txtRevisionReason;
        private System.Windows.Forms.Label lblRevReason;
        private System.Windows.Forms.Label LblRevNo;
        private System.Windows.Forms.TextBox txtCustRev;
        private System.Windows.Forms.CheckBox ChkRev;
    }
}