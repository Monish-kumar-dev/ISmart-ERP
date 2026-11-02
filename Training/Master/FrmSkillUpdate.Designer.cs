namespace SWOT_MFG
{
    partial class FrmSkillUpdate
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSkillUpdate));
            this.TbCntrlSkillUpdate = new System.Windows.Forms.TabControl();
            this.TbAdd = new System.Windows.Forms.TabPage();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GrdSummary = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label7 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.textBox5 = new System.Windows.Forms.TextBox();
            this.textBox4 = new System.Windows.Forms.TextBox();
            this.textBox3 = new System.Windows.Forms.TextBox();
            this.textBox2 = new System.Windows.Forms.TextBox();
            this.TxtLastUpdatedDate = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.DTPEnt = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.lbldept = new System.Windows.Forms.Label();
            this.TxtDepartment = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtdeptCode = new System.Windows.Forms.TextBox();
            this.TbEdit = new System.Windows.Forms.TabPage();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.LblSIssNo = new System.Windows.Forms.Label();
            this.FGrdProgram = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtSEntryNo = new System.Windows.Forms.TextBox();
            this.LblELocationHelp = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnGet = new System.Windows.Forms.Button();
            this.BtnShow = new System.Windows.Forms.Button();
            this.TxtSkillCategory = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtsskillCategory = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.TbCntrlSkillUpdate.SuspendLayout();
            this.TbAdd.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.TbEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FGrdProgram)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCntrlSkillUpdate
            // 
            this.TbCntrlSkillUpdate.Controls.Add(this.TbAdd);
            this.TbCntrlSkillUpdate.Controls.Add(this.TbEdit);
            this.TbCntrlSkillUpdate.Dock = System.Windows.Forms.DockStyle.Fill;
            this.TbCntrlSkillUpdate.Location = new System.Drawing.Point(0, 0);
            this.TbCntrlSkillUpdate.Name = "TbCntrlSkillUpdate";
            this.TbCntrlSkillUpdate.SelectedIndex = 0;
            this.TbCntrlSkillUpdate.Size = new System.Drawing.Size(1000, 509);
            this.TbCntrlSkillUpdate.TabIndex = 0;
            this.TbCntrlSkillUpdate.SelectedIndexChanged += new System.EventHandler(this.TbCntrlSkillUpdate_SelectedIndexChanged);
            // 
            // TbAdd
            // 
            this.TbAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbAdd.Controls.Add(this.BtnSubmit);
            this.TbAdd.Controls.Add(this.BtnCancel);
            this.TbAdd.Controls.Add(this.groupBox2);
            this.TbAdd.Controls.Add(this.groupBox1);
            this.TbAdd.Location = new System.Drawing.Point(4, 22);
            this.TbAdd.Name = "TbAdd";
            this.TbAdd.Padding = new System.Windows.Forms.Padding(3);
            this.TbAdd.Size = new System.Drawing.Size(992, 483);
            this.TbAdd.TabIndex = 0;
            this.TbAdd.Text = "Add";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(399, 438);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 18;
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
            this.BtnCancel.Location = new System.Drawing.Point(482, 438);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 19;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdSummary);
            this.groupBox2.Location = new System.Drawing.Point(3, 139);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(986, 292);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GrdSummary
            // 
            this.GrdSummary.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdSummary.BackColor = System.Drawing.Color.White;
            this.GrdSummary.BackColorAlternate = System.Drawing.Color.Transparent;
            this.GrdSummary.BackColorFixed = System.Drawing.Color.Moccasin;
            this.GrdSummary.BackColorSel = System.Drawing.Color.OliveDrab;
            this.GrdSummary.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdSummary.Cols = 14;
            this.GrdSummary.ColumnInfo = resources.GetString("GrdSummary.ColumnInfo");
            this.GrdSummary.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdSummary.FixedCols = 0;
            this.GrdSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdSummary.ForeColor = System.Drawing.Color.Black;
            this.GrdSummary.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdSummary.ForeColorSel = System.Drawing.Color.White;
            this.GrdSummary.GridColor = System.Drawing.Color.Silver;
            this.GrdSummary.GridColorFixed = System.Drawing.Color.Black;
            this.GrdSummary.Location = new System.Drawing.Point(3, 16);
            this.GrdSummary.Name = "GrdSummary";
            this.GrdSummary.NodeClosedPicture = null;
            this.GrdSummary.NodeOpenPicture = null;
            this.GrdSummary.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdSummary.OutlineCol = 0;
            this.GrdSummary.Rows = 1;
            this.GrdSummary.Size = new System.Drawing.Size(980, 273);
            this.GrdSummary.StyleInfo = resources.GetString("GrdSummary.StyleInfo");
            this.GrdSummary.TabIndex = 2;
            this.GrdSummary.Tree.Column = 0;
            this.GrdSummary.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdSummary.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdSummary.KeyPressEdit += new C1.Win.C1FlexGrid.KeyPressEditEventHandler(this.GrdSummary_KeyPressEdit);
            this.GrdSummary.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdSummary_KeyDown);
            this.GrdSummary.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdSummary_KeyPress);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TxtSkillCategory);
            this.groupBox1.Controls.Add(this.label8);
            this.groupBox1.Controls.Add(this.label7);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.textBox5);
            this.groupBox1.Controls.Add(this.textBox4);
            this.groupBox1.Controls.Add(this.textBox3);
            this.groupBox1.Controls.Add(this.textBox2);
            this.groupBox1.Controls.Add(this.TxtLastUpdatedDate);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.DTPEnt);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.lbldept);
            this.groupBox1.Controls.Add(this.TxtDepartment);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtdeptCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(986, 137);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Monotype Corsiva", 12F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.OrangeRed;
            this.label7.Location = new System.Drawing.Point(762, 59);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(211, 72);
            this.label7.TabIndex = 19798;
            this.label7.Text = "Can operate Independently ,\r\n he can set the machine and \r\ncan educate other trai" +
    "nees also\t\t\t\t\t\t\t\t\t\t\t\t\t\r\n\t\t\t\t\t\t\t\t\t\t\t\t\t\r\n";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Monotype Corsiva", 12F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.OrangeRed;
            this.label6.Location = new System.Drawing.Point(526, 64);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(158, 54);
            this.label6.TabIndex = 19797;
            this.label6.Text = "Can operate machine \r\nindependently \r\n& can do minor settings.";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Monotype Corsiva", 12F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.OrangeRed;
            this.label5.Location = new System.Drawing.Point(307, 68);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(146, 36);
            this.label5.TabIndex = 19796;
            this.label5.Text = "Can Operate machine\r\n Independently\t";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Monotype Corsiva", 12F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.OrangeRed;
            this.label4.Location = new System.Drawing.Point(94, 62);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(142, 54);
            this.label4.TabIndex = 19795;
            this.label4.Text = "Can operate machine\r\n With Help\t\t\t\t\t\t\t\t\r\n\t\t\t\t\t\t\t\t";
            // 
            // textBox5
            // 
            this.textBox5.BackColor = System.Drawing.Color.Green;
            this.textBox5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBox5.Location = new System.Drawing.Point(704, 74);
            this.textBox5.Multiline = true;
            this.textBox5.Name = "textBox5";
            this.textBox5.Size = new System.Drawing.Size(40, 29);
            this.textBox5.TabIndex = 19794;
            this.textBox5.Text = "4";
            this.textBox5.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // textBox4
            // 
            this.textBox4.BackColor = System.Drawing.Color.Green;
            this.textBox4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBox4.Location = new System.Drawing.Point(479, 74);
            this.textBox4.Multiline = true;
            this.textBox4.Name = "textBox4";
            this.textBox4.Size = new System.Drawing.Size(40, 29);
            this.textBox4.TabIndex = 19793;
            this.textBox4.Text = "3";
            this.textBox4.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // textBox3
            // 
            this.textBox3.BackColor = System.Drawing.Color.Green;
            this.textBox3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBox3.Location = new System.Drawing.Point(261, 74);
            this.textBox3.Multiline = true;
            this.textBox3.Name = "textBox3";
            this.textBox3.Size = new System.Drawing.Size(40, 29);
            this.textBox3.TabIndex = 19792;
            this.textBox3.Text = "2";
            this.textBox3.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // textBox2
            // 
            this.textBox2.BackColor = System.Drawing.Color.Green;
            this.textBox2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBox2.Location = new System.Drawing.Point(48, 74);
            this.textBox2.Multiline = true;
            this.textBox2.Name = "textBox2";
            this.textBox2.Size = new System.Drawing.Size(40, 29);
            this.textBox2.TabIndex = 19791;
            this.textBox2.Text = "1";
            this.textBox2.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // TxtLastUpdatedDate
            // 
            this.TxtLastUpdatedDate.Enabled = false;
            this.TxtLastUpdatedDate.Location = new System.Drawing.Point(798, 15);
            this.TxtLastUpdatedDate.Name = "TxtLastUpdatedDate";
            this.TxtLastUpdatedDate.ReadOnly = true;
            this.TxtLastUpdatedDate.Size = new System.Drawing.Size(103, 20);
            this.TxtLastUpdatedDate.TabIndex = 19790;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(677, 16);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(115, 15);
            this.label3.TabIndex = 19789;
            this.label3.Text = "Last Updated Date :";
            // 
            // DTPEnt
            // 
            this.DTPEnt.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTPEnt.Location = new System.Drawing.Point(555, 15);
            this.DTPEnt.Name = "DTPEnt";
            this.DTPEnt.Size = new System.Drawing.Size(103, 20);
            this.DTPEnt.TabIndex = 19788;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(480, 16);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(69, 15);
            this.label2.TabIndex = 19787;
            this.label2.Text = "Entry Date :";
            // 
            // lbldept
            // 
            this.lbldept.AutoSize = true;
            this.lbldept.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbldept.ForeColor = System.Drawing.Color.Blue;
            this.lbldept.Location = new System.Drawing.Point(374, 16);
            this.lbldept.Name = "lbldept";
            this.lbldept.Size = new System.Drawing.Size(100, 14);
            this.lbldept.TabIndex = 19786;
            this.lbldept.Text = "Press F1 For Help";
            // 
            // TxtDepartment
            // 
            this.TxtDepartment.Location = new System.Drawing.Point(126, 14);
            this.TxtDepartment.Name = "TxtDepartment";
            this.TxtDepartment.Size = new System.Drawing.Size(242, 20);
            this.TxtDepartment.TabIndex = 3;
            this.TxtDepartment.DoubleClick += new System.EventHandler(this.TxtDepartment_DoubleClick);
            this.TxtDepartment.Enter += new System.EventHandler(this.TxtDepartment_Enter);
            this.TxtDepartment.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDepartment_KeyDown);
            this.TxtDepartment.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDepartment_KeyPress);
            this.TxtDepartment.Leave += new System.EventHandler(this.TxtDepartment_Leave);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(45, 15);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(78, 15);
            this.label1.TabIndex = 2;
            this.label1.Text = "Department :";
            // 
            // TxtdeptCode
            // 
            this.TxtdeptCode.Location = new System.Drawing.Point(126, 14);
            this.TxtdeptCode.Name = "TxtdeptCode";
            this.TxtdeptCode.Size = new System.Drawing.Size(242, 20);
            this.TxtdeptCode.TabIndex = 4;
            // 
            // TbEdit
            // 
            this.TbEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbEdit.Controls.Add(this.label9);
            this.TbEdit.Controls.Add(this.TxtsskillCategory);
            this.TbEdit.Controls.Add(this.textBox1);
            this.TbEdit.Controls.Add(this.LblSIssNo);
            this.TbEdit.Controls.Add(this.FGrdProgram);
            this.TbEdit.Controls.Add(this.TxtSEntryNo);
            this.TbEdit.Controls.Add(this.LblELocationHelp);
            this.TbEdit.Controls.Add(this.button1);
            this.TbEdit.Controls.Add(this.BtnGet);
            this.TbEdit.Controls.Add(this.BtnShow);
            this.TbEdit.Location = new System.Drawing.Point(4, 22);
            this.TbEdit.Name = "TbEdit";
            this.TbEdit.Padding = new System.Windows.Forms.Padding(3);
            this.TbEdit.Size = new System.Drawing.Size(992, 483);
            this.TbEdit.TabIndex = 1;
            this.TbEdit.Text = "Edit";
            // 
            // textBox1
            // 
            this.textBox1.Location = new System.Drawing.Point(794, 11);
            this.textBox1.MaxLength = 1;
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(100, 20);
            this.textBox1.TabIndex = 19798;
            this.textBox1.Visible = false;
            // 
            // LblSIssNo
            // 
            this.LblSIssNo.AutoSize = true;
            this.LblSIssNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSIssNo.Location = new System.Drawing.Point(142, 17);
            this.LblSIssNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSIssNo.Name = "LblSIssNo";
            this.LblSIssNo.Size = new System.Drawing.Size(77, 15);
            this.LblSIssNo.TabIndex = 19797;
            this.LblSIssNo.Text = "Department :";
            // 
            // FGrdProgram
            // 
            this.FGrdProgram.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Both;
            this.FGrdProgram.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FGrdProgram.ColumnInfo = resources.GetString("FGrdProgram.ColumnInfo");
            this.FGrdProgram.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FGrdProgram.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FGrdProgram.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FGrdProgram.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FGrdProgram.Location = new System.Drawing.Point(98, 82);
            this.FGrdProgram.Name = "FGrdProgram";
            this.FGrdProgram.Rows.Count = 2;
            this.FGrdProgram.Rows.DefaultSize = 20;
            this.FGrdProgram.Rows.MaxSize = 40;
            this.FGrdProgram.Rows.MinSize = 20;
            this.FGrdProgram.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FGrdProgram.ShowCursor = true;
            this.FGrdProgram.Size = new System.Drawing.Size(694, 389);
            this.FGrdProgram.StyleInfo = resources.GetString("FGrdProgram.StyleInfo");
            this.FGrdProgram.TabIndex = 19793;
            this.FGrdProgram.Tag = "";
            this.FGrdProgram.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FGrdProgram_MouseClick);
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSEntryNo.Location = new System.Drawing.Point(222, 14);
            this.TxtSEntryNo.MaxLength = 50;
            this.TxtSEntryNo.Name = "TxtSEntryNo";
            this.TxtSEntryNo.Size = new System.Drawing.Size(164, 21);
            this.TxtSEntryNo.TabIndex = 19791;
            this.TxtSEntryNo.Tag = "";
            this.TxtSEntryNo.DragDrop += new System.Windows.Forms.DragEventHandler(this.TxtSEntryNo_DragDrop);
            this.TxtSEntryNo.DoubleClick += new System.EventHandler(this.TxtSEntryNo_DoubleClick);
            this.TxtSEntryNo.Enter += new System.EventHandler(this.TxtSEntryNo_Enter);
            this.TxtSEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEntryNo_KeyDown);
            this.TxtSEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEntryNo_KeyPress);
            this.TxtSEntryNo.Leave += new System.EventHandler(this.TxtSEntryNo_Leave);
            // 
            // LblELocationHelp
            // 
            this.LblELocationHelp.AutoSize = true;
            this.LblELocationHelp.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblELocationHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblELocationHelp.Location = new System.Drawing.Point(392, 18);
            this.LblELocationHelp.Name = "LblELocationHelp";
            this.LblELocationHelp.Size = new System.Drawing.Size(100, 14);
            this.LblELocationHelp.TabIndex = 19792;
            this.LblELocationHelp.Text = "Press F1 For Help";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(688, 11);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 19796;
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
            this.BtnGet.Location = new System.Drawing.Point(607, 11);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 19794;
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
            this.BtnShow.Location = new System.Drawing.Point(526, 11);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(75, 30);
            this.BtnShow.TabIndex = 19795;
            this.BtnShow.Text = "&All";
            this.BtnShow.UseVisualStyleBackColor = false;
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // TxtSkillCategory
            // 
            this.TxtSkillCategory.Location = new System.Drawing.Point(126, 42);
            this.TxtSkillCategory.Name = "TxtSkillCategory";
            this.TxtSkillCategory.ReadOnly = true;
            this.TxtSkillCategory.Size = new System.Drawing.Size(242, 20);
            this.TxtSkillCategory.TabIndex = 19800;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(36, 44);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(87, 15);
            this.label8.TabIndex = 19799;
            this.label8.Text = "Skill Category :";
            // 
            // TxtsskillCategory
            // 
            this.TxtsskillCategory.BackColor = System.Drawing.SystemColors.Window;
            this.TxtsskillCategory.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsskillCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtsskillCategory.Location = new System.Drawing.Point(222, 41);
            this.TxtsskillCategory.MaxLength = 50;
            this.TxtsskillCategory.Name = "TxtsskillCategory";
            this.TxtsskillCategory.ReadOnly = true;
            this.TxtsskillCategory.Size = new System.Drawing.Size(164, 21);
            this.TxtsskillCategory.TabIndex = 19799;
            this.TxtsskillCategory.Tag = "";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(131, 44);
            this.label9.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(88, 15);
            this.label9.TabIndex = 19800;
            this.label9.Text = "Skill Category :";
            // 
            // FrmSkillUpdate
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1000, 509);
            this.Controls.Add(this.TbCntrlSkillUpdate);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSkillUpdate";
            this.Text = "Skill Update";
            this.Load += new System.EventHandler(this.FrmSkillUpdate_Load);
            this.TbCntrlSkillUpdate.ResumeLayout(false);
            this.TbAdd.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.TbEdit.ResumeLayout(false);
            this.TbEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FGrdProgram)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCntrlSkillUpdate;
        private System.Windows.Forms.TabPage TbAdd;
        private System.Windows.Forms.TabPage TbEdit;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtDepartment;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdSummary;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblSIssNo;
        private C1.Win.C1FlexGrid.C1FlexGrid FGrdProgram;
        private System.Windows.Forms.TextBox TxtSEntryNo;
        private System.Windows.Forms.Label LblELocationHelp;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.Button BtnShow;
        private System.Windows.Forms.TextBox TxtdeptCode;
        private System.Windows.Forms.Label lbldept;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtLastUpdatedDate;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DateTimePicker DTPEnt;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox textBox5;
        private System.Windows.Forms.TextBox textBox4;
        private System.Windows.Forms.TextBox textBox3;
        private System.Windows.Forms.TextBox textBox2;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox textBox1;
        private System.Windows.Forms.TextBox TxtSkillCategory;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.TextBox TxtsskillCategory;
    }
}