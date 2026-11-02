namespace SWOT_MFG
{
    partial class FrmSkillMaster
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSkillMaster));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.LblOpHlp = new System.Windows.Forms.Label();
            this.TxtoperationName = new System.Windows.Forms.TextBox();
            this.TxtOperationCode = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtSkillCategory = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.FlxDepartment = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.FlxSkills = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.TbCntrlSkill = new System.Windows.Forms.TabControl();
            this.TbAdd = new System.Windows.Forms.TabPage();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.TbEdit = new System.Windows.Forms.TabPage();
            this.LblSIssNo = new System.Windows.Forms.Label();
            this.FGrdProgram = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtSEntryNo = new System.Windows.Forms.TextBox();
            this.LblELocationHelp = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnGet = new System.Windows.Forms.Button();
            this.BtnShow = new System.Windows.Forms.Button();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.groupBox4.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxDepartment)).BeginInit();
            this.groupBox3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSkills)).BeginInit();
            this.TbCntrlSkill.SuspendLayout();
            this.TbAdd.SuspendLayout();
            this.TbEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FGrdProgram)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.LblOpHlp);
            this.groupBox1.Controls.Add(this.TxtoperationName);
            this.groupBox1.Controls.Add(this.TxtOperationCode);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtSkillCategory);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Location = new System.Drawing.Point(6, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(772, 70);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // LblOpHlp
            // 
            this.LblOpHlp.AutoSize = true;
            this.LblOpHlp.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblOpHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblOpHlp.Location = new System.Drawing.Point(309, 43);
            this.LblOpHlp.Name = "LblOpHlp";
            this.LblOpHlp.Size = new System.Drawing.Size(51, 14);
            this.LblOpHlp.TabIndex = 19787;
            this.LblOpHlp.Text = "Press F1";
            // 
            // TxtoperationName
            // 
            this.TxtoperationName.Location = new System.Drawing.Point(109, 40);
            this.TxtoperationName.Name = "TxtoperationName";
            this.TxtoperationName.Size = new System.Drawing.Size(196, 20);
            this.TxtoperationName.TabIndex = 4;
            this.TxtoperationName.DoubleClick += new System.EventHandler(this.TxtoperationName_DoubleClick);
            this.TxtoperationName.Enter += new System.EventHandler(this.TxtoperationName_Enter);
            this.TxtoperationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtoperationName_KeyDown);
            this.TxtoperationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtoperationName_KeyPress);
            this.TxtoperationName.Leave += new System.EventHandler(this.TxtoperationName_Leave);
            // 
            // TxtOperationCode
            // 
            this.TxtOperationCode.Location = new System.Drawing.Point(109, 40);
            this.TxtOperationCode.Name = "TxtOperationCode";
            this.TxtOperationCode.Size = new System.Drawing.Size(196, 20);
            this.TxtOperationCode.TabIndex = 3;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(36, 40);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(67, 15);
            this.label2.TabIndex = 2;
            this.label2.Text = "Operation :";
            // 
            // TxtSkillCategory
            // 
            this.TxtSkillCategory.Location = new System.Drawing.Point(486, 38);
            this.TxtSkillCategory.Name = "TxtSkillCategory";
            this.TxtSkillCategory.Size = new System.Drawing.Size(242, 20);
            this.TxtSkillCategory.TabIndex = 1;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(394, 39);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(87, 15);
            this.label1.TabIndex = 0;
            this.label1.Text = "Skill Category :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.groupBox4);
            this.groupBox2.Controls.Add(this.groupBox3);
            this.groupBox2.Location = new System.Drawing.Point(5, 74);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(770, 253);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // groupBox4
            // 
            this.groupBox4.Controls.Add(this.FlxDepartment);
            this.groupBox4.Location = new System.Drawing.Point(360, 10);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(405, 236);
            this.groupBox4.TabIndex = 1;
            this.groupBox4.TabStop = false;
            this.groupBox4.Text = "Department";
            // 
            // FlxDepartment
            // 
            this.FlxDepartment.Cols = 4;
            this.FlxDepartment.ColumnInfo = resources.GetString("FlxDepartment.ColumnInfo");
            this.FlxDepartment.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxDepartment.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlxDepartment.Location = new System.Drawing.Point(3, 16);
            this.FlxDepartment.Name = "FlxDepartment";
            this.FlxDepartment.NodeClosedPicture = null;
            this.FlxDepartment.NodeOpenPicture = null;
            this.FlxDepartment.OutlineCol = -1;
            this.FlxDepartment.Rows = 2;
            this.FlxDepartment.Size = new System.Drawing.Size(399, 217);
            this.FlxDepartment.TabIndex = 0;
            this.FlxDepartment.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.FlxSkills);
            this.groupBox3.Location = new System.Drawing.Point(3, 10);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(351, 236);
            this.groupBox3.TabIndex = 0;
            this.groupBox3.TabStop = false;
            this.groupBox3.Text = "Skill List";
            // 
            // FlxSkills
            // 
            this.FlxSkills.Cols = 2;
            this.FlxSkills.ColumnInfo = resources.GetString("FlxSkills.ColumnInfo");
            this.FlxSkills.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxSkills.ExtendLastCol = true;
            this.FlxSkills.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlxSkills.Location = new System.Drawing.Point(3, 16);
            this.FlxSkills.Name = "FlxSkills";
            this.FlxSkills.NodeClosedPicture = null;
            this.FlxSkills.NodeOpenPicture = null;
            this.FlxSkills.OutlineCol = -1;
            this.FlxSkills.Rows = 2;
            this.FlxSkills.Size = new System.Drawing.Size(345, 217);
            this.FlxSkills.TabIndex = 0;
            this.FlxSkills.Tag = "S";
            this.FlxSkills.TreeColor = System.Drawing.Color.DarkGray;
            this.FlxSkills.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxSkills_KeyDown);
            // 
            // TbCntrlSkill
            // 
            this.TbCntrlSkill.Controls.Add(this.TbAdd);
            this.TbCntrlSkill.Controls.Add(this.TbEdit);
            this.TbCntrlSkill.Dock = System.Windows.Forms.DockStyle.Fill;
            this.TbCntrlSkill.Location = new System.Drawing.Point(0, 0);
            this.TbCntrlSkill.Name = "TbCntrlSkill";
            this.TbCntrlSkill.SelectedIndex = 0;
            this.TbCntrlSkill.Size = new System.Drawing.Size(786, 405);
            this.TbCntrlSkill.TabIndex = 2;
            this.TbCntrlSkill.SelectedIndexChanged += new System.EventHandler(this.TbCntrlSkill_SelectedIndexChanged);
            // 
            // TbAdd
            // 
            this.TbAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbAdd.Controls.Add(this.BtnSubmit);
            this.TbAdd.Controls.Add(this.BtnCancel);
            this.TbAdd.Controls.Add(this.groupBox1);
            this.TbAdd.Controls.Add(this.groupBox2);
            this.TbAdd.Location = new System.Drawing.Point(4, 22);
            this.TbAdd.Name = "TbAdd";
            this.TbAdd.Padding = new System.Windows.Forms.Padding(3);
            this.TbAdd.Size = new System.Drawing.Size(778, 379);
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
            this.BtnSubmit.Location = new System.Drawing.Point(310, 338);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 16;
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
            this.BtnCancel.Location = new System.Drawing.Point(393, 338);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 17;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TbEdit
            // 
            this.TbEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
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
            this.TbEdit.Size = new System.Drawing.Size(778, 379);
            this.TbEdit.TabIndex = 1;
            this.TbEdit.Text = "Edit";
            // 
            // LblSIssNo
            // 
            this.LblSIssNo.AutoSize = true;
            this.LblSIssNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSIssNo.Location = new System.Drawing.Point(71, 23);
            this.LblSIssNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSIssNo.Name = "LblSIssNo";
            this.LblSIssNo.Size = new System.Drawing.Size(88, 15);
            this.LblSIssNo.TabIndex = 19790;
            this.LblSIssNo.Text = "Skill Category :";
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
            this.FGrdProgram.Location = new System.Drawing.Point(42, 56);
            this.FGrdProgram.Name = "FGrdProgram";
            this.FGrdProgram.Rows.Count = 2;
            this.FGrdProgram.Rows.DefaultSize = 20;
            this.FGrdProgram.Rows.MaxSize = 40;
            this.FGrdProgram.Rows.MinSize = 20;
            this.FGrdProgram.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FGrdProgram.ShowCursor = true;
            this.FGrdProgram.Size = new System.Drawing.Size(694, 303);
            this.FGrdProgram.StyleInfo = resources.GetString("FGrdProgram.StyleInfo");
            this.FGrdProgram.TabIndex = 19786;
            this.FGrdProgram.Tag = "";
            this.FGrdProgram.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FGrdProgram_MouseClick);
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSEntryNo.Location = new System.Drawing.Point(166, 23);
            this.TxtSEntryNo.MaxLength = 50;
            this.TxtSEntryNo.Name = "TxtSEntryNo";
            this.TxtSEntryNo.Size = new System.Drawing.Size(164, 21);
            this.TxtSEntryNo.TabIndex = 19784;
            this.TxtSEntryNo.Tag = "";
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
            this.LblELocationHelp.Location = new System.Drawing.Point(336, 27);
            this.LblELocationHelp.Name = "LblELocationHelp";
            this.LblELocationHelp.Size = new System.Drawing.Size(100, 14);
            this.LblELocationHelp.TabIndex = 19785;
            this.LblELocationHelp.Text = "Press F1 For Help";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(632, 20);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 19789;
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
            this.BtnGet.Location = new System.Drawing.Point(551, 20);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 19787;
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
            this.BtnShow.Location = new System.Drawing.Point(470, 20);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(75, 30);
            this.BtnShow.TabIndex = 19788;
            this.BtnShow.Text = "&All";
            this.BtnShow.UseVisualStyleBackColor = false;
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.Location = new System.Drawing.Point(109, 10);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.Size = new System.Drawing.Size(196, 20);
            this.TxtEntryNo.TabIndex = 19789;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(44, 11);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(59, 15);
            this.label3.TabIndex = 19788;
            this.label3.Text = "Entry No :";
            // 
            // FrmSkillMaster
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(786, 405);
            this.Controls.Add(this.TbCntrlSkill);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSkillMaster";
            this.Text = "Skill Master";
            this.Load += new System.EventHandler(this.FrmSkillMaster_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox4.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxDepartment)).EndInit();
            this.groupBox3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxSkills)).EndInit();
            this.TbCntrlSkill.ResumeLayout(false);
            this.TbAdd.ResumeLayout(false);
            this.TbEdit.ResumeLayout(false);
            this.TbEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FGrdProgram)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.TextBox TxtSkillCategory;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TabControl TbCntrlSkill;
        private System.Windows.Forms.TabPage TbAdd;
        private System.Windows.Forms.TabPage TbEdit;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.GroupBox groupBox4;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxDepartment;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxSkills;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblSIssNo;
        private C1.Win.C1FlexGrid.C1FlexGrid FGrdProgram;
        private System.Windows.Forms.TextBox TxtSEntryNo;
        private System.Windows.Forms.Label LblELocationHelp;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.Button BtnShow;
        private System.Windows.Forms.TextBox TxtoperationName;
        private System.Windows.Forms.TextBox TxtOperationCode;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label LblOpHlp;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Label label3;
    }
}