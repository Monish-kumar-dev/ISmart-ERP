namespace SWOT_MFG
{
    partial class ItemSpec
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(ItemSpec));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtEntry = new System.Windows.Forms.TextBox();
            this.CmbTyp = new System.Windows.Forms.ComboBox();
            this.label = new System.Windows.Forms.Label();
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Tbpg1 = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.GrdItmSpec = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.tbpg2 = new System.Windows.Forms.TabPage();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtType = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.FlxGridType = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            this.tabControl1.SuspendLayout();
            this.Tbpg1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdItmSpec)).BeginInit();
            this.tbpg2.SuspendLayout();
            this.groupBox3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGridType)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.TxtEntry);
            this.groupBox1.Controls.Add(this.CmbTyp);
            this.groupBox1.Controls.Add(this.label);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(488, 61);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = " ";
            // 
            // TxtEntry
            // 
            this.TxtEntry.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntry.Location = new System.Drawing.Point(275, 21);
            this.TxtEntry.Name = "TxtEntry";
            this.TxtEntry.Size = new System.Drawing.Size(100, 20);
            this.TxtEntry.TabIndex = 2;
            this.TxtEntry.Visible = false;
            // 
            // CmbTyp
            // 
            this.CmbTyp.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbTyp.FormattingEnabled = true;
            this.CmbTyp.Items.AddRange(new object[] {
            "Select",
            "Angles",
            "Sheet/Plate/Flat",
            "Rectangular Tube",
            "Solid Round",
            "Round Tube",
            "Channels",
            "Roll/Coil",
            "Square Tube",
            "Square Bar",
            "Perforated Sheet",
            "Profilling Component",
            "Hexagonal Bar"});
            this.CmbTyp.Location = new System.Drawing.Point(53, 19);
            this.CmbTyp.Name = "CmbTyp";
            this.CmbTyp.Size = new System.Drawing.Size(139, 21);
            this.CmbTyp.TabIndex = 1;
            // 
            // label
            // 
            this.label.AutoSize = true;
            this.label.Location = new System.Drawing.Point(11, 23);
            this.label.Name = "label";
            this.label.Size = new System.Drawing.Size(37, 13);
            this.label.TabIndex = 0;
            this.label.Text = "Type :";
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Tbpg1);
            this.tabControl1.Controls.Add(this.tbpg2);
            this.tabControl1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tabControl1.Location = new System.Drawing.Point(0, 0);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(502, 369);
            this.tabControl1.TabIndex = 1;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Tbpg1
            // 
            this.Tbpg1.Controls.Add(this.groupBox2);
            this.Tbpg1.Controls.Add(this.groupBox1);
            this.Tbpg1.Location = new System.Drawing.Point(4, 22);
            this.Tbpg1.Name = "Tbpg1";
            this.Tbpg1.Padding = new System.Windows.Forms.Padding(3);
            this.Tbpg1.Size = new System.Drawing.Size(494, 343);
            this.Tbpg1.TabIndex = 0;
            this.Tbpg1.Text = "Add";
            this.Tbpg1.UseVisualStyleBackColor = true;
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.BtnCancel);
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Controls.Add(this.GrdItmSpec);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(3, 64);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(488, 276);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = " ";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(275, 230);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(105, 30);
            this.BtnCancel.TabIndex = 47;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(160, 230);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(105, 30);
            this.BtnSubmit.TabIndex = 46;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // GrdItmSpec
            // 
            this.GrdItmSpec.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdItmSpec.ColumnInfo = resources.GetString("GrdItmSpec.ColumnInfo");
            this.GrdItmSpec.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdItmSpec.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.GrdItmSpec.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdItmSpec.Location = new System.Drawing.Point(14, 19);
            this.GrdItmSpec.Name = "GrdItmSpec";
            this.GrdItmSpec.Rows.Count = 2;
            this.GrdItmSpec.Rows.DefaultSize = 20;
            this.GrdItmSpec.Size = new System.Drawing.Size(457, 197);
            this.GrdItmSpec.StyleInfo = resources.GetString("GrdItmSpec.StyleInfo");
            this.GrdItmSpec.TabIndex = 7;
            this.GrdItmSpec.Tag = "SSNSO";
            this.GrdItmSpec.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdItmSpec_KeyDown);
            // 
            // tbpg2
            // 
            this.tbpg2.Controls.Add(this.groupBox3);
            this.tbpg2.Location = new System.Drawing.Point(4, 22);
            this.tbpg2.Name = "tbpg2";
            this.tbpg2.Padding = new System.Windows.Forms.Padding(3);
            this.tbpg2.Size = new System.Drawing.Size(494, 343);
            this.tbpg2.TabIndex = 1;
            this.tbpg2.Text = "Edit";
            this.tbpg2.UseVisualStyleBackColor = true;
            // 
            // groupBox3
            // 
            this.groupBox3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox3.Controls.Add(this.label1);
            this.groupBox3.Controls.Add(this.TxtType);
            this.groupBox3.Controls.Add(this.BtnShowAll);
            this.groupBox3.Controls.Add(this.FlxGridType);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox3.Location = new System.Drawing.Point(3, 3);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(488, 337);
            this.groupBox3.TabIndex = 0;
            this.groupBox3.TabStop = false;
            this.groupBox3.Text = " ";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(105, 27);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(37, 13);
            this.label1.TabIndex = 48;
            this.label1.Text = "Type :";
            // 
            // TxtType
            // 
            this.TxtType.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtType.Location = new System.Drawing.Point(148, 24);
            this.TxtType.Name = "TxtType";
            this.TxtType.Size = new System.Drawing.Size(120, 20);
            this.TxtType.TabIndex = 47;
            this.TxtType.TextChanged += new System.EventHandler(this.TxtType_TextChanged);
            this.TxtType.DoubleClick += new System.EventHandler(this.TxtType_DoubleClick);
            this.TxtType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtType_KeyDown);
            this.TxtType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtType_KeyPress);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(305, 18);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(93, 30);
            this.BtnShowAll.TabIndex = 45;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FlxGridType
            // 
            this.FlxGridType.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlxGridType.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxGridType.ColumnInfo = resources.GetString("FlxGridType.ColumnInfo");
            this.FlxGridType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGridType.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlxGridType.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGridType.Location = new System.Drawing.Point(56, 64);
            this.FlxGridType.Name = "FlxGridType";
            this.FlxGridType.Rows.Count = 2;
            this.FlxGridType.Rows.DefaultSize = 20;
            this.FlxGridType.Size = new System.Drawing.Size(376, 206);
            this.FlxGridType.StyleInfo = resources.GetString("FlxGridType.StyleInfo");
            this.FlxGridType.TabIndex = 8;
            this.FlxGridType.Tag = "SSNSO";
            this.FlxGridType.Click += new System.EventHandler(this.FlxGridType_Click);
            this.FlxGridType.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxGridType_MouseClick);
            // 
            // ItemSpec
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(502, 369);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "ItemSpec";
            this.Text = "Item Spec";
            this.Load += new System.EventHandler(this.ItemSpec_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.tabControl1.ResumeLayout(false);
            this.Tbpg1.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdItmSpec)).EndInit();
            this.tbpg2.ResumeLayout(false);
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGridType)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Tbpg1;
        private System.Windows.Forms.TabPage tbpg2;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.ComboBox CmbTyp;
        private System.Windows.Forms.Label label;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdItmSpec;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.GroupBox groupBox3;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGridType;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtType;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TextBox TxtEntry;
    }
}