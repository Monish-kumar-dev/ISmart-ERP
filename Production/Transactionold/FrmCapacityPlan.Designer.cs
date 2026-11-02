namespace SWOT_MFG
{
    partial class FrmMachineCapacityPlan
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMachineCapacityPlan));
            this.TbControl = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.c1FlexGrid1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.FlxCapcityPlan = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.FlxGrdBatch = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblJoborder = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.TxtCapPlanNo = new System.Windows.Forms.TextBox();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.lblMonth = new System.Windows.Forms.Label();
            this.LblLocation = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.LblHp = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblJobOrderDate = new System.Windows.Forms.Label();
            this.TxtCapPlanDate = new System.Windows.Forms.TextBox();
            this.LblS3 = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.txtlinename = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.txtmanper = new System.Windows.Forms.TextBox();
            this.TxtPrdPlanNo = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtTotHours = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtLine = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TxtProdPlanDate = new System.Windows.Forms.TextBox();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.Edit = new System.Windows.Forms.TabPage();
            this.TxtCapacityPlanNo = new System.Windows.Forms.TextBox();
            this.LblSPoNo = new System.Windows.Forms.Label();
            this.FlxEPrdPlan = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TbControl.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxCapcityPlan)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatch)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxEPrdPlan)).BeginInit();
            this.SuspendLayout();
            // 
            // TbControl
            // 
            this.TbControl.Controls.Add(this.Add);
            this.TbControl.Controls.Add(this.Edit);
            this.TbControl.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbControl.Location = new System.Drawing.Point(1, 0);
            this.TbControl.Name = "TbControl";
            this.TbControl.SelectedIndex = 0;
            this.TbControl.Size = new System.Drawing.Size(1357, 543);
            this.TbControl.TabIndex = 0;
            this.TbControl.SelectedIndexChanged += new System.EventHandler(this.TbControl_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.AllowDrop = true;
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Add.Controls.Add(this.c1FlexGrid1);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.FlxCapcityPlan);
            this.Add.Controls.Add(this.FlxGrdBatch);
            this.Add.Controls.Add(this.LblJoborder);
            this.Add.Controls.Add(this.CmbMonth);
            this.Add.Controls.Add(this.TxtCapPlanNo);
            this.Add.Controls.Add(this.TxtYear);
            this.Add.Controls.Add(this.TxtAccYear);
            this.Add.Controls.Add(this.lblMonth);
            this.Add.Controls.Add(this.LblLocation);
            this.Add.Controls.Add(this.TxtLocationCode);
            this.Add.Controls.Add(this.TxtLocationName);
            this.Add.Controls.Add(this.LblHp);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.LblJobOrderDate);
            this.Add.Controls.Add(this.TxtCapPlanDate);
            this.Add.Controls.Add(this.LblS3);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Controls.Add(this.txtlinename);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.txtmanper);
            this.Add.Controls.Add(this.TxtPrdPlanNo);
            this.Add.Controls.Add(this.label6);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.TxtTotHours);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.TxtLine);
            this.Add.Controls.Add(this.label7);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.LblHelp);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.label8);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.TxtProdPlanDate);
            this.Add.Controls.Add(this.dateTimePicker1);
            this.Add.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1349, 515);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // c1FlexGrid1
            // 
            this.c1FlexGrid1.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.c1FlexGrid1.ColumnInfo = resources.GetString("c1FlexGrid1.ColumnInfo");
            this.c1FlexGrid1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.c1FlexGrid1.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.c1FlexGrid1.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.c1FlexGrid1.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.c1FlexGrid1.Location = new System.Drawing.Point(607, 31);
            this.c1FlexGrid1.Name = "c1FlexGrid1";
            this.c1FlexGrid1.Rows.Count = 2;
            this.c1FlexGrid1.Rows.DefaultSize = 20;
            this.c1FlexGrid1.ShowCursor = true;
            this.c1FlexGrid1.Size = new System.Drawing.Size(71, 10);
            this.c1FlexGrid1.StyleInfo = resources.GetString("c1FlexGrid1.StyleInfo");
            this.c1FlexGrid1.TabIndex = 6715;
            this.c1FlexGrid1.Visible = false;
            this.c1FlexGrid1.DoubleClick += new System.EventHandler(this.c1FlexGrid1_DoubleClick);
            this.c1FlexGrid1.KeyDown += new System.Windows.Forms.KeyEventHandler(this.c1FlexGrid1_KeyDown);
            this.c1FlexGrid1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.c1FlexGrid1_KeyPress);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(685, 474);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 6705;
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
            this.BtnSubmit.Location = new System.Drawing.Point(586, 474);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 6704;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // FlxCapcityPlan
            // 
            this.FlxCapcityPlan.AllowFiltering = true;
            this.FlxCapcityPlan.ColumnInfo = resources.GetString("FlxCapcityPlan.ColumnInfo");
            this.FlxCapcityPlan.Font = new System.Drawing.Font("Calibri", 9.75F);
            this.FlxCapcityPlan.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxCapcityPlan.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxCapcityPlan.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxCapcityPlan.Location = new System.Drawing.Point(44, 84);
            this.FlxCapcityPlan.Name = "FlxCapcityPlan";
            this.FlxCapcityPlan.Rows.Count = 2;
            this.FlxCapcityPlan.Rows.DefaultSize = 22;
            this.FlxCapcityPlan.ShowCursor = true;
            this.FlxCapcityPlan.Size = new System.Drawing.Size(1258, 384);
            this.FlxCapcityPlan.StyleInfo = resources.GetString("FlxCapcityPlan.StyleInfo");
            this.FlxCapcityPlan.TabIndex = 6697;
            this.FlxCapcityPlan.Tag = "";
            this.FlxCapcityPlan.EnterCell += new System.EventHandler(this.FlxCapcityPlan_EnterCell);
            this.FlxCapcityPlan.Click += new System.EventHandler(this.FlxCapcityPlan_Click);
            this.FlxCapcityPlan.DoubleClick += new System.EventHandler(this.FlxCapcityPlan_DoubleClick);
            this.FlxCapcityPlan.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxCapcityPlan_KeyDown);
            this.FlxCapcityPlan.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxCapcityPlan_KeyPress);
            // 
            // FlxGrdBatch
            // 
            this.FlxGrdBatch.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlxGrdBatch.ColumnInfo = resources.GetString("FlxGrdBatch.ColumnInfo");
            this.FlxGrdBatch.DrawMode = C1.Win.C1FlexGrid.DrawModeEnum.OwnerDraw;
            this.FlxGrdBatch.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold);
            this.FlxGrdBatch.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdBatch.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdBatch.Location = new System.Drawing.Point(685, 31);
            this.FlxGrdBatch.Name = "FlxGrdBatch";
            this.FlxGrdBatch.Rows.Count = 1;
            this.FlxGrdBatch.Rows.DefaultSize = 22;
            this.FlxGrdBatch.Size = new System.Drawing.Size(70, 10);
            this.FlxGrdBatch.StyleInfo = resources.GetString("FlxGrdBatch.StyleInfo");
            this.FlxGrdBatch.TabIndex = 6694;
            this.FlxGrdBatch.Visible = false;
            // 
            // LblJoborder
            // 
            this.LblJoborder.AutoSize = true;
            this.LblJoborder.BackColor = System.Drawing.Color.Transparent;
            this.LblJoborder.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblJoborder.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblJoborder.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblJoborder.Location = new System.Drawing.Point(25, 32);
            this.LblJoborder.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblJoborder.Name = "LblJoborder";
            this.LblJoborder.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblJoborder.Size = new System.Drawing.Size(106, 15);
            this.LblJoborder.TabIndex = 6688;
            this.LblJoborder.Text = "Capacity Plan No :";
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "Jan",
            "Feb",
            "Mar",
            "Apr",
            "May",
            "Jun",
            "Jul",
            "Aug",
            "Sep",
            "Oct",
            "Nov",
            "Dec"});
            this.CmbMonth.Location = new System.Drawing.Point(1037, 6);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(71, 23);
            this.CmbMonth.TabIndex = 6693;
            this.CmbMonth.Tag = "S Month";
            this.CmbMonth.Validated += new System.EventHandler(this.CmbMonth_Validated);
            // 
            // TxtCapPlanNo
            // 
            this.TxtCapPlanNo.AcceptsReturn = true;
            this.TxtCapPlanNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtCapPlanNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCapPlanNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCapPlanNo.Enabled = false;
            this.TxtCapPlanNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCapPlanNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCapPlanNo.Location = new System.Drawing.Point(134, 29);
            this.TxtCapPlanNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtCapPlanNo.MaximumSize = new System.Drawing.Size(110, 26);
            this.TxtCapPlanNo.MaxLength = 100;
            this.TxtCapPlanNo.Name = "TxtCapPlanNo";
            this.TxtCapPlanNo.ReadOnly = true;
            this.TxtCapPlanNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCapPlanNo.Size = new System.Drawing.Size(110, 21);
            this.TxtCapPlanNo.TabIndex = 6683;
            this.TxtCapPlanNo.Tag = "S Capacity Plan No";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Enabled = false;
            this.TxtYear.Location = new System.Drawing.Point(1110, 7);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(89, 23);
            this.TxtYear.TabIndex = 6692;
            this.TxtYear.Tag = "S year";
            this.TxtYear.Leave += new System.EventHandler(this.TxtYear_Leave);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.AcceptsReturn = true;
            this.TxtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtAccYear.Enabled = false;
            this.TxtAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtAccYear.Location = new System.Drawing.Point(244, 29);
            this.TxtAccYear.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtAccYear.MaxLength = 100;
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtAccYear.Size = new System.Drawing.Size(146, 21);
            this.TxtAccYear.TabIndex = 6684;
            this.TxtAccYear.Tag = "";
            // 
            // lblMonth
            // 
            this.lblMonth.AutoSize = true;
            this.lblMonth.Location = new System.Drawing.Point(946, 10);
            this.lblMonth.Name = "lblMonth";
            this.lblMonth.Size = new System.Drawing.Size(87, 15);
            this.lblMonth.TabIndex = 6691;
            this.lblMonth.Text = "Month && Year :";
            // 
            // LblLocation
            // 
            this.LblLocation.AutoSize = true;
            this.LblLocation.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblLocation.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocation.ForeColor = System.Drawing.Color.Black;
            this.LblLocation.Location = new System.Drawing.Point(71, 7);
            this.LblLocation.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocation.Name = "LblLocation";
            this.LblLocation.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocation.Size = new System.Drawing.Size(60, 15);
            this.LblLocation.TabIndex = 6687;
            this.LblLocation.Text = "Location :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationCode.Location = new System.Drawing.Point(134, 4);
            this.TxtLocationCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocationCode.MaxLength = 100;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationCode.Size = new System.Drawing.Size(74, 21);
            this.TxtLocationCode.TabIndex = 6681;
            this.TxtLocationCode.TabStop = false;
            this.TxtLocationCode.Tag = "S Location Code";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.AcceptsReturn = true;
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationName.Location = new System.Drawing.Point(207, 4);
            this.TxtLocationName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtLocationName.MaxLength = 100;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationName.Size = new System.Drawing.Size(184, 21);
            this.TxtLocationName.TabIndex = 6682;
            this.TxtLocationName.Tag = "S Location Name";
            // 
            // LblHp
            // 
            this.LblHp.AutoSize = true;
            this.LblHp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp.ForeColor = System.Drawing.Color.Blue;
            this.LblHp.Location = new System.Drawing.Point(408, 3);
            this.LblHp.Name = "LblHp";
            this.LblHp.Size = new System.Drawing.Size(105, 15);
            this.LblHp.TabIndex = 6679;
            this.LblHp.Text = "Press F1 For Help";
            this.LblHp.Visible = false;
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(391, 4);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 6680;
            this.LblS1.Text = "*";
            // 
            // LblJobOrderDate
            // 
            this.LblJobOrderDate.AutoSize = true;
            this.LblJobOrderDate.BackColor = System.Drawing.Color.Transparent;
            this.LblJobOrderDate.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblJobOrderDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblJobOrderDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblJobOrderDate.Location = new System.Drawing.Point(916, 37);
            this.LblJobOrderDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblJobOrderDate.Name = "LblJobOrderDate";
            this.LblJobOrderDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblJobOrderDate.Size = new System.Drawing.Size(119, 15);
            this.LblJobOrderDate.TabIndex = 6689;
            this.LblJobOrderDate.Text = "Capacity Paln Date  :";
            // 
            // TxtCapPlanDate
            // 
            this.TxtCapPlanDate.AcceptsReturn = true;
            this.TxtCapPlanDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtCapPlanDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCapPlanDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCapPlanDate.Enabled = false;
            this.TxtCapPlanDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCapPlanDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCapPlanDate.Location = new System.Drawing.Point(1038, 33);
            this.TxtCapPlanDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtCapPlanDate.MaximumSize = new System.Drawing.Size(110, 22);
            this.TxtCapPlanDate.MaxLength = 100;
            this.TxtCapPlanDate.Name = "TxtCapPlanDate";
            this.TxtCapPlanDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCapPlanDate.Size = new System.Drawing.Size(87, 21);
            this.TxtCapPlanDate.TabIndex = 6685;
            this.TxtCapPlanDate.Tag = "D Capacity Plan Date";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(1145, 36);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(12, 15);
            this.LblS3.TabIndex = 6690;
            this.LblS3.Text = "*";
            // 
            // DTP1
            // 
            this.DTP1.Enabled = false;
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(1123, 33);
            this.DTP1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(20, 21);
            this.DTP1.TabIndex = 6686;
            this.DTP1.Value = new System.DateTime(2011, 12, 6, 0, 0, 0, 0);
            // 
            // groupBox1
            // 
            this.groupBox1.Location = new System.Drawing.Point(489, 10);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(420, 105);
            this.groupBox1.TabIndex = 6719;
            this.groupBox1.TabStop = false;
            // 
            // txtlinename
            // 
            this.txtlinename.BackColor = System.Drawing.Color.White;
            this.txtlinename.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtlinename.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtlinename.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtlinename.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtlinename.Location = new System.Drawing.Point(1039, 58);
            this.txtlinename.Margin = new System.Windows.Forms.Padding(4);
            this.txtlinename.MaxLength = 100;
            this.txtlinename.Name = "txtlinename";
            this.txtlinename.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtlinename.Size = new System.Drawing.Size(104, 21);
            this.txtlinename.TabIndex = 6718;
            this.txtlinename.TabStop = false;
            this.txtlinename.Tag = "";
            this.txtlinename.Text = "0";
            this.txtlinename.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtlinename_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(584, 23);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(126, 15);
            this.label1.TabIndex = 6717;
            this.label1.Text = "Manpower Required :";
            // 
            // txtmanper
            // 
            this.txtmanper.BackColor = System.Drawing.Color.White;
            this.txtmanper.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtmanper.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtmanper.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtmanper.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtmanper.Location = new System.Drawing.Point(712, 20);
            this.txtmanper.Margin = new System.Windows.Forms.Padding(4);
            this.txtmanper.MaxLength = 100;
            this.txtmanper.Name = "txtmanper";
            this.txtmanper.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtmanper.Size = new System.Drawing.Size(75, 21);
            this.txtmanper.TabIndex = 6716;
            this.txtmanper.TabStop = false;
            this.txtmanper.Tag = "";
            this.txtmanper.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtmanper_KeyPress);
            this.txtmanper.Validating += new System.ComponentModel.CancelEventHandler(this.txtmanper_Validating);
            // 
            // TxtPrdPlanNo
            // 
            this.TxtPrdPlanNo.BackColor = System.Drawing.Color.White;
            this.TxtPrdPlanNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPrdPlanNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPrdPlanNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPrdPlanNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPrdPlanNo.Location = new System.Drawing.Point(711, 49);
            this.TxtPrdPlanNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtPrdPlanNo.MaxLength = 100;
            this.TxtPrdPlanNo.Name = "TxtPrdPlanNo";
            this.TxtPrdPlanNo.ReadOnly = true;
            this.TxtPrdPlanNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPrdPlanNo.Size = new System.Drawing.Size(74, 21);
            this.TxtPrdPlanNo.TabIndex = 6714;
            this.TxtPrdPlanNo.TabStop = false;
            this.TxtPrdPlanNo.Tag = "";
            this.TxtPrdPlanNo.DoubleClick += new System.EventHandler(this.TxtPrdPlanNo_DoubleClick);
            this.TxtPrdPlanNo.Enter += new System.EventHandler(this.TxtPrdPlanNo_Enter);
            this.TxtPrdPlanNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPrdPlanNo_KeyDown);
            this.TxtPrdPlanNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPrdPlanNo_KeyPress);
            this.TxtPrdPlanNo.Leave += new System.EventHandler(this.TxtPrdPlanNo_Leave);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.Color.Transparent;
            this.label6.Cursor = System.Windows.Forms.Cursors.Default;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label6.Location = new System.Drawing.Point(936, 61);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label6.Size = new System.Drawing.Size(99, 15);
            this.label6.TabIndex = 6710;
            this.label6.Text = "Efficienct Factor :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label3.Cursor = System.Windows.Forms.Cursors.Default;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Black;
            this.label3.Location = new System.Drawing.Point(621, 91);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label3.Size = new System.Drawing.Size(90, 15);
            this.label3.TabIndex = 6701;
            this.label3.Text = "Total Plan Hrs :";
            // 
            // TxtTotHours
            // 
            this.TxtTotHours.BackColor = System.Drawing.Color.White;
            this.TxtTotHours.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotHours.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtTotHours.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotHours.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtTotHours.Location = new System.Drawing.Point(715, 88);
            this.TxtTotHours.Margin = new System.Windows.Forms.Padding(4);
            this.TxtTotHours.MaxLength = 100;
            this.TxtTotHours.Name = "TxtTotHours";
            this.TxtTotHours.ReadOnly = true;
            this.TxtTotHours.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtTotHours.Size = new System.Drawing.Size(74, 21);
            this.TxtTotHours.TabIndex = 6700;
            this.TxtTotHours.TabStop = false;
            this.TxtTotHours.Tag = "";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(52, 57);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(76, 15);
            this.label2.TabIndex = 6699;
            this.label2.Text = "Leave Days :";
            // 
            // TxtLine
            // 
            this.TxtLine.BackColor = System.Drawing.Color.White;
            this.TxtLine.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLine.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLine.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLine.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLine.Location = new System.Drawing.Point(134, 56);
            this.TxtLine.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLine.MaxLength = 100;
            this.TxtLine.Name = "TxtLine";
            this.TxtLine.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLine.Size = new System.Drawing.Size(257, 21);
            this.TxtLine.TabIndex = 6698;
            this.TxtLine.TabStop = false;
            this.TxtLine.Tag = "";
            this.TxtLine.DoubleClick += new System.EventHandler(this.TxtLine_DoubleClick);
            this.TxtLine.Enter += new System.EventHandler(this.TxtLine_Enter);
            this.TxtLine.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLine_KeyDown);
            this.TxtLine.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLine_KeyPress);
            this.TxtLine.Leave += new System.EventHandler(this.TxtLine_Leave);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(715, 45);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(105, 15);
            this.label7.TabIndex = 6712;
            this.label7.Text = "Press F1 For Help";
            this.label7.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.Transparent;
            this.label4.Cursor = System.Windows.Forms.Cursors.Default;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label4.Location = new System.Drawing.Point(659, 51);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label4.Size = new System.Drawing.Size(132, 15);
            this.label4.TabIndex = 6711;
            this.label4.Text = "Production Paln Date  :";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(761, 88);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 6702;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(745, 89);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(12, 15);
            this.label5.TabIndex = 6703;
            this.label5.Text = "*";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(701, 47);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(12, 15);
            this.label8.TabIndex = 6713;
            this.label8.Text = "*";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(799, 72);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 6696;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // TxtProdPlanDate
            // 
            this.TxtProdPlanDate.AcceptsReturn = true;
            this.TxtProdPlanDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtProdPlanDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProdPlanDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtProdPlanDate.Enabled = false;
            this.TxtProdPlanDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProdPlanDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtProdPlanDate.Location = new System.Drawing.Point(794, 49);
            this.TxtProdPlanDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtProdPlanDate.MaximumSize = new System.Drawing.Size(110, 22);
            this.TxtProdPlanDate.MaxLength = 100;
            this.TxtProdPlanDate.Name = "TxtProdPlanDate";
            this.TxtProdPlanDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtProdPlanDate.Size = new System.Drawing.Size(87, 21);
            this.TxtProdPlanDate.TabIndex = 6708;
            this.TxtProdPlanDate.Tag = "";
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Enabled = false;
            this.dateTimePicker1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker1.Location = new System.Drawing.Point(879, 49);
            this.dateTimePicker1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(20, 21);
            this.dateTimePicker1.TabIndex = 6709;
            this.dateTimePicker1.Value = new System.DateTime(2011, 12, 6, 0, 0, 0, 0);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Edit.Controls.Add(this.TxtCapacityPlanNo);
            this.Edit.Controls.Add(this.LblSPoNo);
            this.Edit.Controls.Add(this.FlxEPrdPlan);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1349, 515);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // TxtCapacityPlanNo
            // 
            this.TxtCapacityPlanNo.AcceptsReturn = true;
            this.TxtCapacityPlanNo.BackColor = System.Drawing.Color.White;
            this.TxtCapacityPlanNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCapacityPlanNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCapacityPlanNo.Location = new System.Drawing.Point(514, 22);
            this.TxtCapacityPlanNo.Name = "TxtCapacityPlanNo";
            this.TxtCapacityPlanNo.Size = new System.Drawing.Size(249, 23);
            this.TxtCapacityPlanNo.TabIndex = 90;
            this.TxtCapacityPlanNo.Tag = "";
            this.TxtCapacityPlanNo.TextChanged += new System.EventHandler(this.TxtCapacityPlanNo_TextChanged);
            this.TxtCapacityPlanNo.DoubleClick += new System.EventHandler(this.TxtCapacityPlanNo_DoubleClick);
            this.TxtCapacityPlanNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCapacityPlanNo_KeyDown);
            // 
            // LblSPoNo
            // 
            this.LblSPoNo.AutoSize = true;
            this.LblSPoNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblSPoNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSPoNo.Location = new System.Drawing.Point(404, 26);
            this.LblSPoNo.Name = "LblSPoNo";
            this.LblSPoNo.Size = new System.Drawing.Size(107, 15);
            this.LblSPoNo.TabIndex = 92;
            this.LblSPoNo.Text = "Capacity Plan No :";
            // 
            // FlxEPrdPlan
            // 
            this.FlxEPrdPlan.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlxEPrdPlan.ColumnInfo = resources.GetString("FlxEPrdPlan.ColumnInfo");
            this.FlxEPrdPlan.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxEPrdPlan.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxEPrdPlan.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxEPrdPlan.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxEPrdPlan.Location = new System.Drawing.Point(269, 69);
            this.FlxEPrdPlan.Name = "FlxEPrdPlan";
            this.FlxEPrdPlan.Rows.Count = 2;
            this.FlxEPrdPlan.Rows.DefaultSize = 20;
            this.FlxEPrdPlan.Size = new System.Drawing.Size(597, 399);
            this.FlxEPrdPlan.StyleInfo = resources.GetString("FlxEPrdPlan.StyleInfo");
            this.FlxEPrdPlan.TabIndex = 89;
            this.FlxEPrdPlan.TabStop = false;
            this.FlxEPrdPlan.Click += new System.EventHandler(this.FlxEPrdPlan_Click);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(889, 26);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(90, 32);
            this.BtnShowAll.TabIndex = 91;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmMachineCapacityPlan
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1370, 544);
            this.Controls.Add(this.TbControl);
            this.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMachineCapacityPlan";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Tag = "Machine Capacity Planning";
            this.Text = "Machine Capacity Planning";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCapacityPlan_FormClosing);
            this.Load += new System.EventHandler(this.FrmCapacityPlan_Load);
            this.TbControl.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxCapcityPlan)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBatch)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxEPrdPlan)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbControl;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label lblMonth;
        public System.Windows.Forms.Label LblLocation;
        public System.Windows.Forms.TextBox TxtLocationCode;
        public System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label LblHp;
        private System.Windows.Forms.Label LblS1;
        public System.Windows.Forms.Label LblJobOrderDate;
        public System.Windows.Forms.TextBox TxtCapPlanDate;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Button BtnProcess;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxCapcityPlan;
        public System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox TxtCapacityPlanNo;
        private System.Windows.Forms.Label LblSPoNo;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxEPrdPlan;
        private System.Windows.Forms.Button BtnShowAll;
        public System.Windows.Forms.TextBox txtlinename;
        public System.Windows.Forms.Label label1;
        public System.Windows.Forms.TextBox txtmanper;
        private C1.Win.C1FlexGrid.C1FlexGrid c1FlexGrid1;
        public System.Windows.Forms.TextBox TxtPrdPlanNo;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label8;
        public System.Windows.Forms.Label label4;
        public System.Windows.Forms.Label label6;
        public System.Windows.Forms.TextBox TxtProdPlanDate;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label label5;
        public System.Windows.Forms.TextBox TxtTotHours;
        public System.Windows.Forms.Label label2;
        public System.Windows.Forms.TextBox TxtLine;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdBatch;
        public System.Windows.Forms.Label LblJoborder;
        public System.Windows.Forms.TextBox TxtCapPlanNo;
        public System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.GroupBox groupBox1;
    }
}