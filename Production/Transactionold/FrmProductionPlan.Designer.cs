namespace SWOT_MFG
{
    partial class FrmProductionPlan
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProductionPlan));
            this.TbControl = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblJoborder = new System.Windows.Forms.Label();
            this.TxtPrdPlanNo = new System.Windows.Forms.TextBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.LblLocation = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.PanelSchedule = new System.Windows.Forms.Panel();
            this.button2 = new System.Windows.Forms.Button();
            this.DTP3 = new System.Windows.Forms.DateTimePicker();
            this.LblFromDate = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.LblToDate = new System.Windows.Forms.Label();
            this.LblS6 = new System.Windows.Forms.Label();
            this.LblS5 = new System.Windows.Forms.Label();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.button1 = new System.Windows.Forms.Button();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.FlexSch = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label1 = new System.Windows.Forms.Label();
            this.lblMonth = new System.Windows.Forms.Label();
            this.lbls4 = new System.Windows.Forms.Label();
            this.txtAppvBy = new System.Windows.Forms.TextBox();
            this.txtPreBy = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.LblHp = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.FlxPrdPlan = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblJobOrderDate = new System.Windows.Forms.Label();
            this.TxtProdPlanDate = new System.Windows.Forms.TextBox();
            this.LblS3 = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.Edit = new System.Windows.Forms.TabPage();
            this.TxtProdPlanNo = new System.Windows.Forms.TextBox();
            this.LblSPoNo = new System.Windows.Forms.Label();
            this.FlxEPrdPlan = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TbControl.SuspendLayout();
            this.Add.SuspendLayout();
            this.PanelSchedule.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexSch)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxPrdPlan)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxEPrdPlan)).BeginInit();
            this.SuspendLayout();
            // 
            // TbControl
            // 
            this.TbControl.Controls.Add(this.Add);
            this.TbControl.Controls.Add(this.Edit);
            this.TbControl.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbControl.Location = new System.Drawing.Point(0, 0);
            this.TbControl.Name = "TbControl";
            this.TbControl.SelectedIndex = 0;
            this.TbControl.Size = new System.Drawing.Size(1249, 534);
            this.TbControl.TabIndex = 0;
            this.TbControl.SelectedIndexChanged += new System.EventHandler(this.TbControl_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Add.Controls.Add(this.LblJoborder);
            this.Add.Controls.Add(this.TxtPrdPlanNo);
            this.Add.Controls.Add(this.TxtAccYear);
            this.Add.Controls.Add(this.LblLocation);
            this.Add.Controls.Add(this.TxtLocationCode);
            this.Add.Controls.Add(this.TxtLocationName);
            this.Add.Controls.Add(this.PanelSchedule);
            this.Add.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1241, 506);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // LblJoborder
            // 
            this.LblJoborder.AutoSize = true;
            this.LblJoborder.BackColor = System.Drawing.Color.Transparent;
            this.LblJoborder.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblJoborder.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblJoborder.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblJoborder.Location = new System.Drawing.Point(67, 34);
            this.LblJoborder.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblJoborder.Name = "LblJoborder";
            this.LblJoborder.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblJoborder.Size = new System.Drawing.Size(81, 15);
            this.LblJoborder.TabIndex = 6673;
            this.LblJoborder.Text = "Planning No :";
            // 
            // TxtPrdPlanNo
            // 
            this.TxtPrdPlanNo.AcceptsReturn = true;
            this.TxtPrdPlanNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtPrdPlanNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPrdPlanNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPrdPlanNo.Enabled = false;
            this.TxtPrdPlanNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPrdPlanNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPrdPlanNo.Location = new System.Drawing.Point(153, 32);
            this.TxtPrdPlanNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtPrdPlanNo.MaximumSize = new System.Drawing.Size(110, 26);
            this.TxtPrdPlanNo.MaxLength = 100;
            this.TxtPrdPlanNo.Name = "TxtPrdPlanNo";
            this.TxtPrdPlanNo.ReadOnly = true;
            this.TxtPrdPlanNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPrdPlanNo.Size = new System.Drawing.Size(74, 21);
            this.TxtPrdPlanNo.TabIndex = 6668;
            this.TxtPrdPlanNo.Tag = "S Production Plan No";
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
            this.TxtAccYear.Location = new System.Drawing.Point(226, 32);
            this.TxtAccYear.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtAccYear.MaxLength = 100;
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtAccYear.Size = new System.Drawing.Size(89, 21);
            this.TxtAccYear.TabIndex = 6669;
            this.TxtAccYear.Tag = "";
            // 
            // LblLocation
            // 
            this.LblLocation.AutoSize = true;
            this.LblLocation.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblLocation.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocation.ForeColor = System.Drawing.Color.Black;
            this.LblLocation.Location = new System.Drawing.Point(88, 8);
            this.LblLocation.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocation.Name = "LblLocation";
            this.LblLocation.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocation.Size = new System.Drawing.Size(60, 15);
            this.LblLocation.TabIndex = 6672;
            this.LblLocation.Text = "Location :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationCode.Location = new System.Drawing.Point(153, 7);
            this.TxtLocationCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocationCode.MaxLength = 100;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationCode.Size = new System.Drawing.Size(74, 21);
            this.TxtLocationCode.TabIndex = 6666;
            this.TxtLocationCode.TabStop = false;
            this.TxtLocationCode.Tag = "S Location Code";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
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
            this.TxtLocationName.Location = new System.Drawing.Point(226, 7);
            this.TxtLocationName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtLocationName.MaxLength = 100;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationName.Size = new System.Drawing.Size(184, 21);
            this.TxtLocationName.TabIndex = 6667;
            this.TxtLocationName.Tag = "S Location Name";
            // 
            // PanelSchedule
            // 
            this.PanelSchedule.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.PanelSchedule.Controls.Add(this.button2);
            this.PanelSchedule.Controls.Add(this.DTP3);
            this.PanelSchedule.Controls.Add(this.LblFromDate);
            this.PanelSchedule.Controls.Add(this.DTP2);
            this.PanelSchedule.Controls.Add(this.LblToDate);
            this.PanelSchedule.Controls.Add(this.LblS6);
            this.PanelSchedule.Controls.Add(this.LblS5);
            this.PanelSchedule.Controls.Add(this.TxtFromDate);
            this.PanelSchedule.Controls.Add(this.TxtToDate);
            this.PanelSchedule.Controls.Add(this.button1);
            this.PanelSchedule.Controls.Add(this.CmbMonth);
            this.PanelSchedule.Controls.Add(this.TxtYear);
            this.PanelSchedule.Controls.Add(this.FlexSch);
            this.PanelSchedule.Controls.Add(this.label1);
            this.PanelSchedule.Controls.Add(this.lblMonth);
            this.PanelSchedule.Controls.Add(this.lbls4);
            this.PanelSchedule.Controls.Add(this.txtAppvBy);
            this.PanelSchedule.Controls.Add(this.txtPreBy);
            this.PanelSchedule.Controls.Add(this.label2);
            this.PanelSchedule.Controls.Add(this.label4);
            this.PanelSchedule.Controls.Add(this.label5);
            this.PanelSchedule.Controls.Add(this.LblHp);
            this.PanelSchedule.Controls.Add(this.LblS1);
            this.PanelSchedule.Controls.Add(this.BtnCancel);
            this.PanelSchedule.Controls.Add(this.BtnSubmit);
            this.PanelSchedule.Controls.Add(this.FlxPrdPlan);
            this.PanelSchedule.Controls.Add(this.BtnProcess);
            this.PanelSchedule.Controls.Add(this.LblJobOrderDate);
            this.PanelSchedule.Controls.Add(this.TxtProdPlanDate);
            this.PanelSchedule.Controls.Add(this.LblS3);
            this.PanelSchedule.Controls.Add(this.DTP1);
            this.PanelSchedule.Location = new System.Drawing.Point(1, 2);
            this.PanelSchedule.Name = "PanelSchedule";
            this.PanelSchedule.Size = new System.Drawing.Size(1352, 533);
            this.PanelSchedule.TabIndex = 6682;
            this.PanelSchedule.Paint += new System.Windows.Forms.PaintEventHandler(this.PanelSchedule_Paint);
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.Black;
            this.button2.Location = new System.Drawing.Point(763, 5);
            this.button2.Margin = new System.Windows.Forms.Padding(4);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(89, 25);
            this.button2.TabIndex = 9934;
            this.button2.Text = "&Export";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // DTP3
            // 
            this.DTP3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP3.Location = new System.Drawing.Point(1158, 38);
            this.DTP3.Margin = new System.Windows.Forms.Padding(4);
            this.DTP3.Name = "DTP3";
            this.DTP3.Size = new System.Drawing.Size(18, 23);
            this.DTP3.TabIndex = 9933;
            this.DTP3.TabStop = false;
            this.DTP3.ValueChanged += new System.EventHandler(this.DTP3_ValueChanged);
            this.DTP3.Validated += new System.EventHandler(this.DTP3_Validated);
            // 
            // LblFromDate
            // 
            this.LblFromDate.AutoSize = true;
            this.LblFromDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFromDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFromDate.Location = new System.Drawing.Point(760, 42);
            this.LblFromDate.Name = "LblFromDate";
            this.LblFromDate.Size = new System.Drawing.Size(69, 15);
            this.LblFromDate.TabIndex = 9928;
            this.LblFromDate.Text = "From Date :";
            this.LblFromDate.Visible = false;
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(942, 38);
            this.DTP2.Margin = new System.Windows.Forms.Padding(4);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 23);
            this.DTP2.TabIndex = 9930;
            this.DTP2.TabStop = false;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // LblToDate
            // 
            this.LblToDate.AutoSize = true;
            this.LblToDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblToDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblToDate.Location = new System.Drawing.Point(1004, 41);
            this.LblToDate.Name = "LblToDate";
            this.LblToDate.Size = new System.Drawing.Size(53, 15);
            this.LblToDate.TabIndex = 9929;
            this.LblToDate.Text = "To Date :";
            this.LblToDate.Visible = false;
            // 
            // LblS6
            // 
            this.LblS6.AutoSize = true;
            this.LblS6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS6.ForeColor = System.Drawing.Color.Blue;
            this.LblS6.Location = new System.Drawing.Point(1060, 42);
            this.LblS6.Name = "LblS6";
            this.LblS6.Size = new System.Drawing.Size(12, 15);
            this.LblS6.TabIndex = 9932;
            this.LblS6.Text = "*";
            this.LblS6.Visible = false;
            // 
            // LblS5
            // 
            this.LblS5.AutoSize = true;
            this.LblS5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS5.ForeColor = System.Drawing.Color.Blue;
            this.LblS5.Location = new System.Drawing.Point(831, 43);
            this.LblS5.Name = "LblS5";
            this.LblS5.Size = new System.Drawing.Size(12, 15);
            this.LblS5.TabIndex = 9931;
            this.LblS5.Text = "*";
            this.LblS5.Visible = false;
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BackColor = System.Drawing.Color.White;
            this.TxtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDate.Location = new System.Drawing.Point(845, 38);
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.Size = new System.Drawing.Size(115, 23);
            this.TxtFromDate.TabIndex = 9926;
            this.TxtFromDate.Tag = "";
            this.TxtFromDate.Enter += new System.EventHandler(this.TxtFromDate_Enter);
            this.TxtFromDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDate_KeyPress);
            this.TxtFromDate.Leave += new System.EventHandler(this.TxtFromDate_Leave);
            // 
            // TxtToDate
            // 
            this.TxtToDate.BackColor = System.Drawing.Color.White;
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(1075, 38);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(101, 23);
            this.TxtToDate.TabIndex = 9927;
            this.TxtToDate.Tag = "";
            this.TxtToDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToDate_KeyPress);
            this.TxtToDate.Leave += new System.EventHandler(this.TxtToDate_Leave);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(549, 31);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(100, 34);
            this.button1.TabIndex = 9925;
            this.button1.Text = "&Schedule";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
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
            this.CmbMonth.Location = new System.Drawing.Point(150, 54);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(71, 23);
            this.CmbMonth.TabIndex = 9924;
            this.CmbMonth.Tag = "";
            this.CmbMonth.SelectedIndexChanged += new System.EventHandler(this.CmbMonth_SelectedIndexChanged);
            this.CmbMonth.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbMonth_KeyDown);
            this.CmbMonth.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbMonth_KeyPress);
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.Color.White;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Location = new System.Drawing.Point(224, 54);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(89, 23);
            this.TxtYear.TabIndex = 9923;
            // 
            // FlexSch
            // 
            this.FlexSch.ColumnInfo = resources.GetString("FlexSch.ColumnInfo");
            this.FlexSch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexSch.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlexSch.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexSch.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexSch.Location = new System.Drawing.Point(7, 85);
            this.FlexSch.Name = "FlexSch";
            this.FlexSch.Rows.Count = 2;
            this.FlexSch.Rows.DefaultSize = 20;
            this.FlexSch.ShowCursor = true;
            this.FlexSch.Size = new System.Drawing.Size(1228, 185);
            this.FlexSch.StyleInfo = resources.GetString("FlexSch.StyleInfo");
            this.FlexSch.TabIndex = 9920;
            this.FlexSch.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(316, 471);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 9917;
            this.label1.Text = "*";
            // 
            // lblMonth
            // 
            this.lblMonth.AutoSize = true;
            this.lblMonth.Location = new System.Drawing.Point(55, 57);
            this.lblMonth.Name = "lblMonth";
            this.lblMonth.Size = new System.Drawing.Size(87, 15);
            this.lblMonth.TabIndex = 6676;
            this.lblMonth.Text = "Month && Year :";
            // 
            // lbls4
            // 
            this.lbls4.AutoSize = true;
            this.lbls4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls4.ForeColor = System.Drawing.Color.Blue;
            this.lbls4.Location = new System.Drawing.Point(1064, 473);
            this.lbls4.Name = "lbls4";
            this.lbls4.Size = new System.Drawing.Size(12, 15);
            this.lbls4.TabIndex = 9919;
            this.lbls4.Text = "*";
            // 
            // txtAppvBy
            // 
            this.txtAppvBy.BackColor = System.Drawing.Color.White;
            this.txtAppvBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtAppvBy.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtAppvBy.Location = new System.Drawing.Point(911, 471);
            this.txtAppvBy.Name = "txtAppvBy";
            this.txtAppvBy.Size = new System.Drawing.Size(150, 21);
            this.txtAppvBy.TabIndex = 9914;
            this.txtAppvBy.Tag = "S Approved By";
            this.txtAppvBy.DoubleClick += new System.EventHandler(this.txtAppvBy_DoubleClick);
            this.txtAppvBy.Enter += new System.EventHandler(this.txtAppvBy_Enter);
            this.txtAppvBy.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtAppvBy_KeyDown);
            this.txtAppvBy.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtAppvBy_KeyPress);
            this.txtAppvBy.Leave += new System.EventHandler(this.txtAppvBy_Leave);
            // 
            // txtPreBy
            // 
            this.txtPreBy.BackColor = System.Drawing.Color.White;
            this.txtPreBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtPreBy.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtPreBy.Location = new System.Drawing.Point(162, 468);
            this.txtPreBy.Name = "txtPreBy";
            this.txtPreBy.Size = new System.Drawing.Size(150, 21);
            this.txtPreBy.TabIndex = 9913;
            this.txtPreBy.Tag = "S Prepared By";
            this.txtPreBy.DoubleClick += new System.EventHandler(this.txtPreBy_DoubleClick);
            this.txtPreBy.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtPreBy_KeyDown);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(1096, 473);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(108, 15);
            this.label2.TabIndex = 9915;
            this.label2.Text = "Press F1  For Help";
            this.label2.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(70, 470);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(80, 15);
            this.label4.TabIndex = 9916;
            this.label4.Text = "Prepared By :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(828, 473);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(80, 15);
            this.label5.TabIndex = 9918;
            this.label5.Text = "Approved By :";
            // 
            // LblHp
            // 
            this.LblHp.AutoSize = true;
            this.LblHp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp.ForeColor = System.Drawing.Color.Blue;
            this.LblHp.Location = new System.Drawing.Point(427, 6);
            this.LblHp.Name = "LblHp";
            this.LblHp.Size = new System.Drawing.Size(105, 15);
            this.LblHp.TabIndex = 250;
            this.LblHp.Text = "Press F1 For Help";
            this.LblHp.Visible = false;
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(410, 7);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 251;
            this.LblS1.Text = "*";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(675, 460);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 247;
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
            this.BtnSubmit.Location = new System.Drawing.Point(576, 460);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 246;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // FlxPrdPlan
            // 
            this.FlxPrdPlan.ColumnInfo = resources.GetString("FlxPrdPlan.ColumnInfo");
            this.FlxPrdPlan.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxPrdPlan.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxPrdPlan.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxPrdPlan.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxPrdPlan.Location = new System.Drawing.Point(7, 282);
            this.FlxPrdPlan.Name = "FlxPrdPlan";
            this.FlxPrdPlan.Rows.Count = 2;
            this.FlxPrdPlan.Rows.DefaultSize = 20;
            this.FlxPrdPlan.ShowCursor = true;
            this.FlxPrdPlan.Size = new System.Drawing.Size(1226, 170);
            this.FlxPrdPlan.StyleInfo = resources.GetString("FlxPrdPlan.StyleInfo");
            this.FlxPrdPlan.TabIndex = 8;
            this.FlxPrdPlan.Tag = "";
            this.FlxPrdPlan.EnterCell += new System.EventHandler(this.FlxPrdPlan_EnterCell);
            this.FlxPrdPlan.Click += new System.EventHandler(this.FlxPrdPlan_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(649, 31);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 244;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblJobOrderDate
            // 
            this.LblJobOrderDate.AutoSize = true;
            this.LblJobOrderDate.BackColor = System.Drawing.Color.Transparent;
            this.LblJobOrderDate.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblJobOrderDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblJobOrderDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblJobOrderDate.Location = new System.Drawing.Point(908, 9);
            this.LblJobOrderDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblJobOrderDate.Name = "LblJobOrderDate";
            this.LblJobOrderDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblJobOrderDate.Size = new System.Drawing.Size(132, 15);
            this.LblJobOrderDate.TabIndex = 6674;
            this.LblJobOrderDate.Text = "Production Paln Date  :";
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
            this.TxtProdPlanDate.Location = new System.Drawing.Point(1043, 6);
            this.TxtProdPlanDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtProdPlanDate.MaximumSize = new System.Drawing.Size(110, 22);
            this.TxtProdPlanDate.MaxLength = 100;
            this.TxtProdPlanDate.Name = "TxtProdPlanDate";
            this.TxtProdPlanDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtProdPlanDate.Size = new System.Drawing.Size(87, 21);
            this.TxtProdPlanDate.TabIndex = 6670;
            this.TxtProdPlanDate.Tag = "D Production Plan Date";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(1150, 9);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(12, 15);
            this.LblS3.TabIndex = 6675;
            this.LblS3.Text = "*";
            // 
            // DTP1
            // 
            this.DTP1.Enabled = false;
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(1128, 6);
            this.DTP1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(20, 21);
            this.DTP1.TabIndex = 6671;
            this.DTP1.Value = new System.DateTime(2011, 12, 6, 0, 0, 0, 0);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Edit.Controls.Add(this.TxtProdPlanNo);
            this.Edit.Controls.Add(this.LblSPoNo);
            this.Edit.Controls.Add(this.FlxEPrdPlan);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1241, 506);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // TxtProdPlanNo
            // 
            this.TxtProdPlanNo.AcceptsReturn = true;
            this.TxtProdPlanNo.BackColor = System.Drawing.Color.White;
            this.TxtProdPlanNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProdPlanNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProdPlanNo.Location = new System.Drawing.Point(396, 20);
            this.TxtProdPlanNo.Name = "TxtProdPlanNo";
            this.TxtProdPlanNo.Size = new System.Drawing.Size(249, 23);
            this.TxtProdPlanNo.TabIndex = 86;
            this.TxtProdPlanNo.Tag = "";
            this.TxtProdPlanNo.TextChanged += new System.EventHandler(this.TxtProdPlanNo_TextChanged);
            this.TxtProdPlanNo.DoubleClick += new System.EventHandler(this.TxtProdPlanNo_DoubleClick);
            this.TxtProdPlanNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProdPlanNo_KeyDown);
            // 
            // LblSPoNo
            // 
            this.LblSPoNo.AutoSize = true;
            this.LblSPoNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblSPoNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSPoNo.Location = new System.Drawing.Point(273, 24);
            this.LblSPoNo.Name = "LblSPoNo";
            this.LblSPoNo.Size = new System.Drawing.Size(119, 15);
            this.LblSPoNo.TabIndex = 88;
            this.LblSPoNo.Text = "Production Plan No :";
            // 
            // FlxEPrdPlan
            // 
            this.FlxEPrdPlan.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlxEPrdPlan.ColumnInfo = resources.GetString("FlxEPrdPlan.ColumnInfo");
            this.FlxEPrdPlan.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxEPrdPlan.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxEPrdPlan.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxEPrdPlan.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxEPrdPlan.Location = new System.Drawing.Point(141, 78);
            this.FlxEPrdPlan.Name = "FlxEPrdPlan";
            this.FlxEPrdPlan.Rows.Count = 2;
            this.FlxEPrdPlan.Rows.DefaultSize = 20;
            this.FlxEPrdPlan.Size = new System.Drawing.Size(957, 399);
            this.FlxEPrdPlan.StyleInfo = resources.GetString("FlxEPrdPlan.StyleInfo");
            this.FlxEPrdPlan.TabIndex = 85;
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
            this.BtnShowAll.Location = new System.Drawing.Point(728, 20);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 87;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmProductionPlan
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1250, 538);
            this.Controls.Add(this.TbControl);
            this.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProductionPlan";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Production Planning";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmProductionPlan_FormClosing);
            this.Load += new System.EventHandler(this.FrmProductionPlan_Load);
            this.TbControl.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.PanelSchedule.ResumeLayout(false);
            this.PanelSchedule.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexSch)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxPrdPlan)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxEPrdPlan)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbControl;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        public System.Windows.Forms.Label LblJoborder;
        public System.Windows.Forms.TextBox TxtPrdPlanNo;
        public System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.Label lblMonth;
        public System.Windows.Forms.Label LblLocation;
        public System.Windows.Forms.TextBox TxtLocationCode;
        public System.Windows.Forms.TextBox TxtLocationName;
        public System.Windows.Forms.Label LblJobOrderDate;
        public System.Windows.Forms.TextBox TxtProdPlanDate;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Panel PanelSchedule;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxPrdPlan;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxEPrdPlan;
        private System.Windows.Forms.TextBox TxtProdPlanNo;
        private System.Windows.Forms.Label LblSPoNo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblHp;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label lbls4;
        private System.Windows.Forms.TextBox txtAppvBy;
        private System.Windows.Forms.TextBox txtPreBy;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label5;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexSch;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Label LblFromDate;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label LblToDate;
        private System.Windows.Forms.Label LblS6;
        private System.Windows.Forms.Label LblS5;
        private System.Windows.Forms.TextBox TxtFromDate;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.DateTimePicker DTP3;
        private System.Windows.Forms.Button button2;
    }
}