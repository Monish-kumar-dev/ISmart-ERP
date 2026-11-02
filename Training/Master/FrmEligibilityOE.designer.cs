namespace SWOT_MFG
{
    partial class FrmEligibilityOE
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmEligibilityOE));
            this.TbCntrl = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.Flxoperation = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.label6 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.LblLevel = new System.Windows.Forms.Label();
            this.GridCapability = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Txtlevel = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnGet = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.LblLvl = new System.Windows.Forms.Label();
            this.TxtLvl = new System.Windows.Forms.TextBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtFromdate = new System.Windows.Forms.TextBox();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.GrdEligibility = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TbCntrl.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Flxoperation)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GridCapability)).BeginInit();
            this.Edit.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.groupBox4.SuspendLayout();
            this.groupBox3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEligibility)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCntrl
            // 
            this.TbCntrl.Controls.Add(this.Add);
            this.TbCntrl.Controls.Add(this.Edit);
            this.TbCntrl.Dock = System.Windows.Forms.DockStyle.Fill;
            this.TbCntrl.Location = new System.Drawing.Point(0, 0);
            this.TbCntrl.Name = "TbCntrl";
            this.TbCntrl.SelectedIndex = 0;
            this.TbCntrl.Size = new System.Drawing.Size(788, 368);
            this.TbCntrl.TabIndex = 440;
            this.TbCntrl.SelectedIndexChanged += new System.EventHandler(this.TbCntrl_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.Controls.Add(this.groupBox2);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(780, 342);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.UseVisualStyleBackColor = true;
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.groupBox2.Controls.Add(this.Flxoperation);
            this.groupBox2.Controls.Add(this.label6);
            this.groupBox2.Controls.Add(this.label3);
            this.groupBox2.Controls.Add(this.LblLevel);
            this.groupBox2.Controls.Add(this.GridCapability);
            this.groupBox2.Controls.Add(this.Txtlevel);
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Controls.Add(this.BtnCancel);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(3, 3);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(774, 336);
            this.groupBox2.TabIndex = 441;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = " ";
            // 
            // Flxoperation
            // 
            this.Flxoperation.Cols = 3;
            this.Flxoperation.ColumnInfo = "3,1,0,0,0,95,Columns:1{Caption:\"Operation Code\";Visible:False;}\t2{Width:300;Capti" +
    "on:\"Operation Name\";AllowEditing:False;Style:\"TextAlign:CenterCenter;\";StyleFixe" +
    "d:\"TextAlign:CenterCenter;\";}\t";
            this.Flxoperation.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.Flxoperation.Location = new System.Drawing.Point(425, 68);
            this.Flxoperation.Name = "Flxoperation";
            this.Flxoperation.NodeClosedPicture = null;
            this.Flxoperation.NodeOpenPicture = null;
            this.Flxoperation.OutlineCol = -1;
            this.Flxoperation.Rows = 2;
            this.Flxoperation.Size = new System.Drawing.Size(336, 207);
            this.Flxoperation.TabIndex = 445;
            this.Flxoperation.TreeColor = System.Drawing.Color.DarkGray;
            this.Flxoperation.DoubleClick += new System.EventHandler(this.Flxoperation_DoubleClick);
            this.Flxoperation.KeyDown += new System.Windows.Forms.KeyEventHandler(this.Flxoperation_KeyDown);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(201, 52);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(136, 13);
            this.label6.TabIndex = 444;
            this.label6.Text = "Press F3 To Insert the Row";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(432, 52);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(141, 13);
            this.label3.TabIndex = 441;
            this.label3.Text = "Press F2 To Delete the Row";
            // 
            // LblLevel
            // 
            this.LblLevel.AutoSize = true;
            this.LblLevel.Location = new System.Drawing.Point(305, 23);
            this.LblLevel.Name = "LblLevel";
            this.LblLevel.Size = new System.Drawing.Size(39, 13);
            this.LblLevel.TabIndex = 7;
            this.LblLevel.Text = "Level :";
            // 
            // GridCapability
            // 
            this.GridCapability.ColumnInfo = resources.GetString("GridCapability.ColumnInfo");
            this.GridCapability.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridCapability.Location = new System.Drawing.Point(10, 68);
            this.GridCapability.Name = "GridCapability";
            this.GridCapability.Rows.Count = 2;
            this.GridCapability.Rows.DefaultSize = 20;
            this.GridCapability.Size = new System.Drawing.Size(403, 207);
            this.GridCapability.StyleInfo = resources.GetString("GridCapability.StyleInfo");
            this.GridCapability.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GridCapability.TabIndex = 440;
            this.GridCapability.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GridCapability_KeyDown);
            // 
            // Txtlevel
            // 
            this.Txtlevel.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtlevel.Location = new System.Drawing.Point(347, 20);
            this.Txtlevel.Name = "Txtlevel";
            this.Txtlevel.Size = new System.Drawing.Size(123, 20);
            this.Txtlevel.TabIndex = 5;
            this.Txtlevel.Validated += new System.EventHandler(this.Txtlevel_Validated);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(305, 288);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(85, 34);
            this.BtnSubmit.TabIndex = 15;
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
            this.BtnCancel.Location = new System.Drawing.Point(396, 288);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(74, 34);
            this.BtnCancel.TabIndex = 439;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // Edit
            // 
            this.Edit.Controls.Add(this.groupBox1);
            this.Edit.Controls.Add(this.groupBox4);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(780, 342);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit ";
            this.Edit.UseVisualStyleBackColor = true;
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.groupBox1.Controls.Add(this.BtnGet);
            this.groupBox1.Controls.Add(this.BtnShowAll);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.LblLvl);
            this.groupBox1.Controls.Add(this.TxtLvl);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtFromdate);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(774, 50);
            this.groupBox1.TabIndex = 2;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = " ";
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(238, 10);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 450;
            this.BtnGet.Text = "Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click_1);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(332, 10);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 451;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click_1);
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(578, 16);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(15, 20);
            this.DTP2.TabIndex = 447;
            this.DTP2.Visible = false;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(538, 18);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(55, 13);
            this.label2.TabIndex = 449;
            this.label2.Text = "To Date  :";
            this.label2.Visible = false;
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Location = new System.Drawing.Point(495, 16);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(98, 20);
            this.TxtTo.TabIndex = 445;
            this.TxtTo.Visible = false;
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(510, 18);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(62, 13);
            this.label1.TabIndex = 448;
            this.label1.Text = "From Date :";
            this.label1.Visible = false;
            // 
            // LblLvl
            // 
            this.LblLvl.AutoSize = true;
            this.LblLvl.Location = new System.Drawing.Point(58, 18);
            this.LblLvl.Name = "LblLvl";
            this.LblLvl.Size = new System.Drawing.Size(39, 13);
            this.LblLvl.TabIndex = 442;
            this.LblLvl.Text = "Level :";
            // 
            // TxtLvl
            // 
            this.TxtLvl.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLvl.Location = new System.Drawing.Point(102, 15);
            this.TxtLvl.Name = "TxtLvl";
            this.TxtLvl.Size = new System.Drawing.Size(100, 20);
            this.TxtLvl.TabIndex = 443;
            this.TxtLvl.DoubleClick += new System.EventHandler(this.TxtLvl_DoubleClick);
            this.TxtLvl.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLvl_KeyDown);
            this.TxtLvl.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLvl_KeyPress);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(578, 15);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(17, 20);
            this.DTP1.TabIndex = 446;
            this.DTP1.Visible = false;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtFromdate
            // 
            this.TxtFromdate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromdate.Location = new System.Drawing.Point(495, 15);
            this.TxtFromdate.Name = "TxtFromdate";
            this.TxtFromdate.Size = new System.Drawing.Size(100, 20);
            this.TxtFromdate.TabIndex = 444;
            this.TxtFromdate.Visible = false;
            this.TxtFromdate.TextChanged += new System.EventHandler(this.TxtFromDt_TextChanged);
            // 
            // groupBox4
            // 
            this.groupBox4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.groupBox4.Controls.Add(this.groupBox3);
            this.groupBox4.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox4.Location = new System.Drawing.Point(3, 3);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(774, 336);
            this.groupBox4.TabIndex = 1;
            this.groupBox4.TabStop = false;
            this.groupBox4.Text = " ";
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.GrdEligibility);
            this.groupBox3.Location = new System.Drawing.Point(0, 56);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(776, 287);
            this.groupBox3.TabIndex = 4;
            this.groupBox3.TabStop = false;
            // 
            // GrdEligibility
            // 
            this.GrdEligibility.AllowFiltering = true;
            this.GrdEligibility.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdEligibility.AutoResize = true;
            this.GrdEligibility.ColumnInfo = resources.GetString("GrdEligibility.ColumnInfo");
            this.GrdEligibility.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdEligibility.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdEligibility.Location = new System.Drawing.Point(3, 16);
            this.GrdEligibility.MinimumSize = new System.Drawing.Size(538, 50);
            this.GrdEligibility.Name = "GrdEligibility";
            this.GrdEligibility.Rows.Count = 2;
            this.GrdEligibility.Rows.DefaultSize = 20;
            this.GrdEligibility.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.GrdEligibility.Size = new System.Drawing.Size(770, 268);
            this.GrdEligibility.StyleInfo = resources.GetString("GrdEligibility.StyleInfo");
            this.GrdEligibility.TabIndex = 3;
            this.GrdEligibility.TabStop = false;
            this.GrdEligibility.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdEligibility_MouseClick);
            // 
            // FrmEligibilityOE
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(788, 368);
            this.Controls.Add(this.TbCntrl);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmEligibilityOE";
            this.Tag = "Level Master";
            this.Text = "Capabilities and Eligibility of the OE";
            this.Load += new System.EventHandler(this.FrmEligibilityOE_Load);
            this.TbCntrl.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Flxoperation)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GridCapability)).EndInit();
            this.Edit.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox4.ResumeLayout(false);
            this.groupBox3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdEligibility)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TabControl TbCntrl;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.TabPage Edit;
        private C1.Win.C1FlexGrid.C1FlexGrid GridCapability;
        private System.Windows.Forms.GroupBox groupBox4;
        private System.Windows.Forms.TextBox TxtLvl;
        private System.Windows.Forms.Label LblLvl;
        private System.Windows.Forms.Label LblLevel;
        private System.Windows.Forms.TextBox Txtlevel;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtFromdate;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label6;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdEligibility;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.GroupBox groupBox3;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic Flxoperation;
    }
}