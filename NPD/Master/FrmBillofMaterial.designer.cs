namespace SWOT_MFG
{
    partial class FrmBillOfMaterial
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBillOfMaterial));
            this.TbCtrlAPQP = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.label21 = new System.Windows.Forms.Label();
            this.TxtApprovedBy = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtPreparedBy = new System.Windows.Forms.TextBox();
            this.label14 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label7 = new System.Windows.Forms.Label();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.LblInsRow = new System.Windows.Forms.Label();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label9 = new System.Windows.Forms.Label();
            this.FlexGrdNet = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblDate = new System.Windows.Forms.Label();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.TxtPartName = new System.Windows.Forms.TextBox();
            this.TxtPartNo = new System.Windows.Forms.TextBox();
            this.label39 = new System.Windows.Forms.Label();
            this.label40 = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.label31 = new System.Windows.Forms.Label();
            this.label41 = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.TxtEntryDate = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblSIssNo = new System.Windows.Forms.Label();
            this.FGrdEquipG = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtSEntryNo = new System.Windows.Forms.TextBox();
            this.LblELocationHelp = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnGet = new System.Windows.Forms.Button();
            this.BtnShow = new System.Windows.Forms.Button();
            this.TbCtrlAPQP.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexGrdNet)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FGrdEquipG)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlAPQP
            // 
            this.TbCtrlAPQP.Controls.Add(this.Add);
            this.TbCtrlAPQP.Controls.Add(this.Edit);
            this.TbCtrlAPQP.Location = new System.Drawing.Point(1, 2);
            this.TbCtrlAPQP.Name = "TbCtrlAPQP";
            this.TbCtrlAPQP.SelectedIndex = 0;
            this.TbCtrlAPQP.Size = new System.Drawing.Size(1006, 474);
            this.TbCtrlAPQP.TabIndex = 0;
            this.TbCtrlAPQP.SelectedIndexChanged += new System.EventHandler(this.TbCtrlAPQP_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.label21);
            this.Add.Controls.Add(this.TxtApprovedBy);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtPreparedBy);
            this.Add.Controls.Add(this.label14);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(998, 448);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // label21
            // 
            this.label21.AutoSize = true;
            this.label21.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label21.ForeColor = System.Drawing.Color.Blue;
            this.label21.Location = new System.Drawing.Point(875, 381);
            this.label21.Name = "label21";
            this.label21.Size = new System.Drawing.Size(58, 15);
            this.label21.TabIndex = 19794;
            this.label21.Text = "Press F1 ";
            this.label21.Visible = false;
            // 
            // TxtApprovedBy
            // 
            this.TxtApprovedBy.BackColor = System.Drawing.Color.White;
            this.TxtApprovedBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtApprovedBy.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtApprovedBy.Location = new System.Drawing.Point(690, 379);
            this.TxtApprovedBy.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtApprovedBy.Name = "TxtApprovedBy";
            this.TxtApprovedBy.ReadOnly = true;
            this.TxtApprovedBy.Size = new System.Drawing.Size(177, 21);
            this.TxtApprovedBy.TabIndex = 19729;
            this.TxtApprovedBy.Tag = "";
            this.TxtApprovedBy.DoubleClick += new System.EventHandler(this.TxtApprovedBy_DoubleClick);
            this.TxtApprovedBy.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtApprovedBy_KeyDown);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(605, 381);
            this.label1.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(83, 15);
            this.label1.TabIndex = 19728;
            this.label1.Text = "Approved By  :";
            // 
            // TxtPreparedBy
            // 
            this.TxtPreparedBy.BackColor = System.Drawing.Color.White;
            this.TxtPreparedBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPreparedBy.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPreparedBy.Location = new System.Drawing.Point(97, 381);
            this.TxtPreparedBy.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtPreparedBy.Name = "TxtPreparedBy";
            this.TxtPreparedBy.ReadOnly = true;
            this.TxtPreparedBy.Size = new System.Drawing.Size(226, 21);
            this.TxtPreparedBy.TabIndex = 9;
            this.TxtPreparedBy.Tag = "";
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.ForeColor = System.Drawing.Color.Black;
            this.label14.Location = new System.Drawing.Point(9, 383);
            this.label14.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(83, 15);
            this.label14.TabIndex = 19727;
            this.label14.Text = "Prepared By  :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(433, 413);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 14;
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
            this.BtnCancel.Location = new System.Drawing.Point(516, 413);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 15;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.label7);
            this.groupBox1.Controls.Add(this.LblDelRow);
            this.groupBox1.Controls.Add(this.LblInsRow);
            this.groupBox1.Controls.Add(this.TxtCustName);
            this.groupBox1.Controls.Add(this.TxtCustCode);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label9);
            this.groupBox1.Controls.Add(this.FlexGrdNet);
            this.groupBox1.Controls.Add(this.LblDate);
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.label11);
            this.groupBox1.Controls.Add(this.TxtPartName);
            this.groupBox1.Controls.Add(this.TxtPartNo);
            this.groupBox1.Controls.Add(this.label39);
            this.groupBox1.Controls.Add(this.label40);
            this.groupBox1.Controls.Add(this.LblHelp);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.label31);
            this.groupBox1.Controls.Add(this.label41);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.TxtEntryDate);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Location = new System.Drawing.Point(2, 2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(991, 359);
            this.groupBox1.TabIndex = 7;
            this.groupBox1.TabStop = false;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(262, 74);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(51, 14);
            this.label7.TabIndex = 19726;
            this.label7.Text = "Press F1";
            this.label7.Visible = false;
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblDelRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(853, 125);
            this.LblDelRow.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(131, 15);
            this.LblDelRow.TabIndex = 19725;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            // 
            // LblInsRow
            // 
            this.LblInsRow.AutoSize = true;
            this.LblInsRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblInsRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsRow.Location = new System.Drawing.Point(12, 125);
            this.LblInsRow.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblInsRow.Name = "LblInsRow";
            this.LblInsRow.Size = new System.Drawing.Size(129, 15);
            this.LblInsRow.TabIndex = 19724;
            this.LblInsRow.Text = "Press F3 To Insert Row";
            // 
            // TxtCustName
            // 
            this.TxtCustName.BackColor = System.Drawing.Color.White;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustName.Location = new System.Drawing.Point(680, 100);
            this.TxtCustName.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.ReadOnly = true;
            this.TxtCustName.Size = new System.Drawing.Size(245, 21);
            this.TxtCustName.TabIndex = 19723;
            this.TxtCustName.Tag = "S Part No";
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.BackColor = System.Drawing.Color.White;
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustCode.Location = new System.Drawing.Point(106, 100);
            this.TxtCustCode.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.ReadOnly = true;
            this.TxtCustCode.Size = new System.Drawing.Size(129, 21);
            this.TxtCustCode.TabIndex = 19722;
            this.TxtCustCode.Tag = "S Part No";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Black;
            this.label6.Location = new System.Drawing.Point(572, 100);
            this.label6.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(103, 15);
            this.label6.TabIndex = 19721;
            this.label6.Text = "Customer Name :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(6, 100);
            this.label2.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(98, 15);
            this.label2.TabIndex = 19720;
            this.label2.Text = "Customer Code :";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Blue;
            this.label9.Location = new System.Drawing.Point(409, 22);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(13, 15);
            this.label9.TabIndex = 19719;
            this.label9.Text = "*";
            // 
            // FlexGrdNet
            // 
            this.FlexGrdNet.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Both;
            this.FlexGrdNet.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlexGrdNet.ColumnInfo = resources.GetString("FlexGrdNet.ColumnInfo");
            this.FlexGrdNet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexGrdNet.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlexGrdNet.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexGrdNet.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexGrdNet.Location = new System.Drawing.Point(10, 143);
            this.FlexGrdNet.Name = "FlexGrdNet";
            this.FlexGrdNet.Rows.Count = 3;
            this.FlexGrdNet.Rows.DefaultSize = 20;
            this.FlexGrdNet.Rows.Fixed = 2;
            this.FlexGrdNet.Rows.MaxSize = 40;
            this.FlexGrdNet.Rows.MinSize = 20;
            this.FlexGrdNet.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlexGrdNet.ShowCursor = true;
            this.FlexGrdNet.Size = new System.Drawing.Size(975, 204);
            this.FlexGrdNet.StyleInfo = resources.GetString("FlexGrdNet.StyleInfo");
            this.FlexGrdNet.TabIndex = 8;
            this.FlexGrdNet.Tag = "SSOOOOOOOOO";
            this.FlexGrdNet.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlexGrdNet_KeyDown);
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(800, 48);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(85, 14);
            this.LblDate.TabIndex = 19717;
            this.LblDate.Text = "(DD/MM/YYYY)";
            this.LblDate.Visible = false;
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Enabled = false;
            this.TxtAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.Location = new System.Drawing.Point(179, 42);
            this.TxtAccYear.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.Size = new System.Drawing.Size(91, 21);
            this.TxtAccYear.TabIndex = 4;
            this.TxtAccYear.TabStop = false;
            this.TxtAccYear.Tag = "S Account Year";
            this.TxtAccYear.TextChanged += new System.EventHandler(this.TxtAccYear_TextChanged);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(929, 78);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(13, 15);
            this.label5.TabIndex = 19714;
            this.label5.Text = "*";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(243, 71);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(13, 15);
            this.label4.TabIndex = 19713;
            this.label4.Text = "*";
            this.label4.Click += new System.EventHandler(this.label4_Click);
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.ForeColor = System.Drawing.Color.Blue;
            this.label11.Location = new System.Drawing.Point(278, 48);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(13, 15);
            this.label11.TabIndex = 19711;
            this.label11.Text = "*";
            // 
            // TxtPartName
            // 
            this.TxtPartName.BackColor = System.Drawing.Color.White;
            this.TxtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartName.Location = new System.Drawing.Point(680, 72);
            this.TxtPartName.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtPartName.Name = "TxtPartName";
            this.TxtPartName.ReadOnly = true;
            this.TxtPartName.Size = new System.Drawing.Size(245, 21);
            this.TxtPartName.TabIndex = 7;
            this.TxtPartName.TabStop = false;
            this.TxtPartName.Tag = "S Part Name";
            // 
            // TxtPartNo
            // 
            this.TxtPartNo.BackColor = System.Drawing.Color.White;
            this.TxtPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartNo.Location = new System.Drawing.Point(106, 71);
            this.TxtPartNo.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtPartNo.Name = "TxtPartNo";
            this.TxtPartNo.ReadOnly = true;
            this.TxtPartNo.Size = new System.Drawing.Size(129, 21);
            this.TxtPartNo.TabIndex = 6;
            this.TxtPartNo.Tag = "S Part No";
            this.TxtPartNo.DoubleClick += new System.EventHandler(this.TxtPartNo_DoubleClick);
            this.TxtPartNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartNo_KeyDown);
            this.TxtPartNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartNo_KeyPress);
            // 
            // label39
            // 
            this.label39.AutoSize = true;
            this.label39.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label39.ForeColor = System.Drawing.Color.Black;
            this.label39.Location = new System.Drawing.Point(603, 74);
            this.label39.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label39.Name = "label39";
            this.label39.Size = new System.Drawing.Size(72, 15);
            this.label39.TabIndex = 19704;
            this.label39.Text = "Part Name :";
            // 
            // label40
            // 
            this.label40.AutoSize = true;
            this.label40.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label40.ForeColor = System.Drawing.Color.Black;
            this.label40.Location = new System.Drawing.Point(50, 71);
            this.label40.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label40.Name = "label40";
            this.label40.Size = new System.Drawing.Size(54, 15);
            this.label40.TabIndex = 19703;
            this.label40.Text = "Part No :";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(428, 23);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(51, 14);
            this.LblHelp.TabIndex = 126;
            this.LblHelp.Text = "Press F1";
            this.LblHelp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(188, 18);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(215, 21);
            this.TxtLocationName.TabIndex = 2;
            this.TxtLocationName.TabStop = false;
            // 
            // label31
            // 
            this.label31.AutoSize = true;
            this.label31.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label31.Location = new System.Drawing.Point(12, 20);
            this.label31.Name = "label31";
            this.label31.Size = new System.Drawing.Size(92, 15);
            this.label31.TabIndex = 19700;
            this.label31.Text = "Location Code :";
            // 
            // label41
            // 
            this.label41.AutoSize = true;
            this.label41.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label41.ForeColor = System.Drawing.Color.Black;
            this.label41.Location = new System.Drawing.Point(603, 50);
            this.label41.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label41.Name = "label41";
            this.label41.Size = new System.Drawing.Size(69, 15);
            this.label41.TabIndex = 19697;
            this.label41.Text = "Entry Date :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(106, 18);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(88, 21);
            this.TxtLocationCode.TabIndex = 1;
            this.TxtLocationCode.Tag = "S Location";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Enabled = false;
            this.TxtEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryNo.Location = new System.Drawing.Point(106, 42);
            this.TxtEntryNo.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(73, 21);
            this.TxtEntryNo.TabIndex = 3;
            this.TxtEntryNo.TabStop = false;
            this.TxtEntryNo.Tag = "S Entry No";
            // 
            // TxtEntryDate
            // 
            this.TxtEntryDate.AcceptsReturn = true;
            this.TxtEntryDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtEntryDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtEntryDate.Enabled = false;
            this.TxtEntryDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryDate.ForeColor = System.Drawing.Color.Black;
            this.TxtEntryDate.Location = new System.Drawing.Point(680, 48);
            this.TxtEntryDate.MaxLength = 10;
            this.TxtEntryDate.Name = "TxtEntryDate";
            this.TxtEntryDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtEntryDate.Size = new System.Drawing.Size(114, 21);
            this.TxtEntryDate.TabIndex = 5;
            this.TxtEntryDate.TabStop = false;
            this.TxtEntryDate.Tag = "D Entry Date";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(45, 46);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(59, 15);
            this.label3.TabIndex = 19698;
            this.label3.Text = "Entry No :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.LblSIssNo);
            this.Edit.Controls.Add(this.FGrdEquipG);
            this.Edit.Controls.Add(this.TxtSEntryNo);
            this.Edit.Controls.Add(this.LblELocationHelp);
            this.Edit.Controls.Add(this.button1);
            this.Edit.Controls.Add(this.BtnGet);
            this.Edit.Controls.Add(this.BtnShow);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(998, 448);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // LblSIssNo
            // 
            this.LblSIssNo.AutoSize = true;
            this.LblSIssNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSIssNo.Location = new System.Drawing.Point(174, 23);
            this.LblSIssNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSIssNo.Name = "LblSIssNo";
            this.LblSIssNo.Size = new System.Drawing.Size(59, 15);
            this.LblSIssNo.TabIndex = 19726;
            this.LblSIssNo.Text = "Entry No :";
            // 
            // FGrdEquipG
            // 
            this.FGrdEquipG.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Both;
            this.FGrdEquipG.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FGrdEquipG.ColumnInfo = resources.GetString("FGrdEquipG.ColumnInfo");
            this.FGrdEquipG.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FGrdEquipG.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FGrdEquipG.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FGrdEquipG.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FGrdEquipG.Location = new System.Drawing.Point(14, 68);
            this.FGrdEquipG.Name = "FGrdEquipG";
            this.FGrdEquipG.Rows.Count = 2;
            this.FGrdEquipG.Rows.DefaultSize = 20;
            this.FGrdEquipG.Rows.MaxSize = 40;
            this.FGrdEquipG.Rows.MinSize = 20;
            this.FGrdEquipG.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FGrdEquipG.ShowCursor = true;
            this.FGrdEquipG.Size = new System.Drawing.Size(969, 329);
            this.FGrdEquipG.StyleInfo = resources.GetString("FGrdEquipG.StyleInfo");
            this.FGrdEquipG.TabIndex = 19721;
            this.FGrdEquipG.Tag = "";
            this.FGrdEquipG.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FGrdEquipG_MouseClick);
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSEntryNo.Location = new System.Drawing.Point(240, 20);
            this.TxtSEntryNo.MaxLength = 50;
            this.TxtSEntryNo.Name = "TxtSEntryNo";
            this.TxtSEntryNo.Size = new System.Drawing.Size(128, 21);
            this.TxtSEntryNo.TabIndex = 55;
            this.TxtSEntryNo.Tag = "";
            this.TxtSEntryNo.DoubleClick += new System.EventHandler(this.TxtSEntryNo_DoubleClick);
            this.TxtSEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEntryNo_KeyDown);
            this.TxtSEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEntryNo_KeyPress);
            // 
            // LblELocationHelp
            // 
            this.LblELocationHelp.AutoSize = true;
            this.LblELocationHelp.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblELocationHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblELocationHelp.Location = new System.Drawing.Point(374, 24);
            this.LblELocationHelp.Name = "LblELocationHelp";
            this.LblELocationHelp.Size = new System.Drawing.Size(100, 14);
            this.LblELocationHelp.TabIndex = 63;
            this.LblELocationHelp.Text = "Press F1 For Help";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(839, 17);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 19724;
            this.button1.Text = "C&lear";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(758, 17);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 19722;
            this.BtnGet.Text = "&Filter";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // BtnShow
            // 
            this.BtnShow.BackColor = System.Drawing.Color.White;
            this.BtnShow.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShow.BackgroundImage")));
            this.BtnShow.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShow.ForeColor = System.Drawing.Color.White;
            this.BtnShow.Location = new System.Drawing.Point(677, 17);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(75, 30);
            this.BtnShow.TabIndex = 19723;
            this.BtnShow.Text = "&All";
            this.BtnShow.UseVisualStyleBackColor = false;
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // FrmBillOfMaterial
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1008, 473);
            this.Controls.Add(this.TbCtrlAPQP);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmBillOfMaterial";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Bill of Material,Responsibility-Development";
            this.Activated += new System.EventHandler(this.FrmNETG_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmNETG_FormClosing);
            this.Load += new System.EventHandler(this.FrmNETG_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmNETG_KeyPress);
            this.TbCtrlAPQP.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexGrdNet)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FGrdEquipG)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlAPQP;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label label31;
        private System.Windows.Forms.Label label41;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.TextBox TxtEntryNo;
        public System.Windows.Forms.TextBox TxtEntryDate;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtPartName;
        private System.Windows.Forms.TextBox TxtPartNo;
        private System.Windows.Forms.Label label39;
        private System.Windows.Forms.Label label40;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.TextBox TxtPreparedBy;
        private System.Windows.Forms.Label label14;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexGrdNet;
        private System.Windows.Forms.TabPage Edit;
        private C1.Win.C1FlexGrid.C1FlexGrid FGrdEquipG;
        private System.Windows.Forms.TextBox TxtSEntryNo;
        private System.Windows.Forms.Label LblELocationHelp;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.Button BtnShow;
        private System.Windows.Forms.Label LblSIssNo;
        private System.Windows.Forms.TextBox TxtApprovedBy;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label21;
        private System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label LblInsRow;
        private System.Windows.Forms.Label LblDelRow;
        private System.Windows.Forms.Label label7;

    }
}