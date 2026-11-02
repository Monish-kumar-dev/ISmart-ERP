namespace SWOT_MFG
{
    partial class MaterialCategoryMaster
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(MaterialCategoryMaster));
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.cmbTallyCategory = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.lblTallyCategory = new System.Windows.Forms.Label();
            this.LblItemCategory = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtMaterialType = new System.Windows.Forms.TextBox();
            this.TxtItemCategory = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.label4 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.lblMaterialType = new System.Windows.Forms.Label();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.button2 = new System.Windows.Forms.Button();
            this.TxtSMainGroupName = new System.Windows.Forms.TextBox();
            this.LblSMaterialCategory = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TxtSMainGroupCode = new System.Windows.Forms.TextBox();
            this.GrdMainCategory = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMainCategory)).BeginInit();
            this.SuspendLayout();
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.cmbTallyCategory);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.lblTallyCategory);
            this.GrpAdd.Controls.Add(this.LblItemCategory);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.TxtMaterialType);
            this.GrpAdd.Controls.Add(this.TxtItemCategory);
            this.GrpAdd.Controls.Add(this.label3);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.label4);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.lblMaterialType);
            this.GrpAdd.Location = new System.Drawing.Point(0, 0);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Size = new System.Drawing.Size(682, 145);
            this.GrpAdd.TabIndex = 0;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // cmbTallyCategory
            // 
            this.cmbTallyCategory.BackColor = System.Drawing.Color.White;
            this.cmbTallyCategory.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbTallyCategory.FormattingEnabled = true;
            this.cmbTallyCategory.Items.AddRange(new object[] {
            "RAW MATERIAL",
            "CONSUMABLES",
            "JOB WORK",
            "SERVICE"});
            this.cmbTallyCategory.Location = new System.Drawing.Point(183, 69);
            this.cmbTallyCategory.Name = "cmbTallyCategory";
            this.cmbTallyCategory.Size = new System.Drawing.Size(204, 21);
            this.cmbTallyCategory.TabIndex = 29;
            this.cmbTallyCategory.Tag = "S Tally Category";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label1.Location = new System.Drawing.Point(169, 74);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 28;
            this.label1.Text = "*";
            // 
            // lblTallyCategory
            // 
            this.lblTallyCategory.AutoSize = true;
            this.lblTallyCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblTallyCategory.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lblTallyCategory.Location = new System.Drawing.Point(81, 72);
            this.lblTallyCategory.Name = "lblTallyCategory";
            this.lblTallyCategory.Size = new System.Drawing.Size(92, 15);
            this.lblTallyCategory.TabIndex = 27;
            this.lblTallyCategory.Text = "Tally Category  :";
            // 
            // LblItemCategory
            // 
            this.LblItemCategory.AutoSize = true;
            this.LblItemCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblItemCategory.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblItemCategory.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.LblItemCategory.Location = new System.Drawing.Point(79, 19);
            this.LblItemCategory.Name = "LblItemCategory";
            this.LblItemCategory.Size = new System.Drawing.Size(91, 15);
            this.LblItemCategory.TabIndex = 21;
            this.LblItemCategory.Text = "Item Category  :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label2.Location = new System.Drawing.Point(168, 22);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 22;
            this.label2.Text = "*";
            // 
            // TxtMaterialType
            // 
            this.TxtMaterialType.BackColor = System.Drawing.Color.White;
            this.TxtMaterialType.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMaterialType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtMaterialType.Location = new System.Drawing.Point(182, 43);
            this.TxtMaterialType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtMaterialType.MaxLength = 75;
            this.TxtMaterialType.Name = "TxtMaterialType";
            this.TxtMaterialType.Size = new System.Drawing.Size(204, 21);
            this.TxtMaterialType.TabIndex = 19;
            this.TxtMaterialType.Tag = "S Material Type";
            this.TxtMaterialType.DoubleClick += new System.EventHandler(this.TxtMaterialType_DoubleClick);
            this.TxtMaterialType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMaterialType_KeyDown);
            this.TxtMaterialType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMaterialType_KeyPress);
            // 
            // TxtItemCategory
            // 
            this.TxtItemCategory.BackColor = System.Drawing.Color.White;
            this.TxtItemCategory.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtItemCategory.Location = new System.Drawing.Point(182, 18);
            this.TxtItemCategory.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtItemCategory.MaxLength = 100;
            this.TxtItemCategory.Name = "TxtItemCategory";
            this.TxtItemCategory.Size = new System.Drawing.Size(204, 21);
            this.TxtItemCategory.TabIndex = 18;
            this.TxtItemCategory.Tag = "S Item Category";
            this.TxtItemCategory.Click += new System.EventHandler(this.TxtItemCategory_Click);
            this.TxtItemCategory.DoubleClick += new System.EventHandler(this.TxtItemCategory_DoubleClick);
            this.TxtItemCategory.Enter += new System.EventHandler(this.TxtItemCategory_Enter);
            this.TxtItemCategory.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCategory_KeyDown);
            this.TxtItemCategory.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCategory_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label3.Location = new System.Drawing.Point(532, 111);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(94, 13);
            this.label3.TabIndex = 26;
            this.label3.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold);
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnSubmit.Location = new System.Drawing.Point(266, 103);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 20;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label4.Location = new System.Drawing.Point(168, 47);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 25;
            this.label4.Text = "*";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold);
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnCancel.Location = new System.Drawing.Point(343, 103);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 23;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // lblMaterialType
            // 
            this.lblMaterialType.AutoSize = true;
            this.lblMaterialType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblMaterialType.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lblMaterialType.Location = new System.Drawing.Point(80, 45);
            this.lblMaterialType.Name = "lblMaterialType";
            this.lblMaterialType.Size = new System.Drawing.Size(90, 15);
            this.lblMaterialType.TabIndex = 24;
            this.lblMaterialType.Text = "Material Type  :";
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.button2);
            this.GrpEdit.Controls.Add(this.TxtSMainGroupName);
            this.GrpEdit.Controls.Add(this.LblSMaterialCategory);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.TxtSMainGroupCode);
            this.GrpEdit.Controls.Add(this.GrdMainCategory);
            this.GrpEdit.Location = new System.Drawing.Point(0, 151);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Size = new System.Drawing.Size(682, 294);
            this.GrpEdit.TabIndex = 1;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.White;
            this.button2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button2.BackgroundImage")));
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold);
            this.button2.ForeColor = System.Drawing.Color.White;
            this.button2.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.button2.Location = new System.Drawing.Point(446, 22);
            this.button2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(75, 30);
            this.button2.TabIndex = 26;
            this.button2.Text = "Get";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // TxtSMainGroupName
            // 
            this.TxtSMainGroupName.BackColor = System.Drawing.Color.LightGray;
            this.TxtSMainGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSMainGroupName.Enabled = false;
            this.TxtSMainGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtSMainGroupName.Location = new System.Drawing.Point(279, 28);
            this.TxtSMainGroupName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSMainGroupName.MaxLength = 50;
            this.TxtSMainGroupName.Name = "TxtSMainGroupName";
            this.TxtSMainGroupName.ReadOnly = true;
            this.TxtSMainGroupName.Size = new System.Drawing.Size(151, 21);
            this.TxtSMainGroupName.TabIndex = 25;
            this.TxtSMainGroupName.TabStop = false;
            // 
            // LblSMaterialCategory
            // 
            this.LblSMaterialCategory.AutoSize = true;
            this.LblSMaterialCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblSMaterialCategory.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.LblSMaterialCategory.Location = new System.Drawing.Point(51, 30);
            this.LblSMaterialCategory.Name = "LblSMaterialCategory";
            this.LblSMaterialCategory.Size = new System.Drawing.Size(109, 15);
            this.LblSMaterialCategory.TabIndex = 23;
            this.LblSMaterialCategory.Text = "Material Category :";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold);
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnShowAll.Location = new System.Drawing.Point(525, 22);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 27;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // TxtSMainGroupCode
            // 
            this.TxtSMainGroupCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSMainGroupCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSMainGroupCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtSMainGroupCode.Location = new System.Drawing.Point(165, 28);
            this.TxtSMainGroupCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSMainGroupCode.MaxLength = 50;
            this.TxtSMainGroupCode.Name = "TxtSMainGroupCode";
            this.TxtSMainGroupCode.Size = new System.Drawing.Size(114, 21);
            this.TxtSMainGroupCode.TabIndex = 24;
            this.TxtSMainGroupCode.DoubleClick += new System.EventHandler(this.TxtSMainGroupCode_DoubleClick);
            this.TxtSMainGroupCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSMainGroupCode_KeyDown);
            this.TxtSMainGroupCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSMainGroupCode_KeyPress);
            // 
            // GrdMainCategory
            // 
            this.GrdMainCategory.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdMainCategory.AllowEditing = false;
            this.GrdMainCategory.AutoGenerateColumns = false;
            this.GrdMainCategory.ColumnInfo = resources.GetString("GrdMainCategory.ColumnInfo");
            this.GrdMainCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdMainCategory.Location = new System.Drawing.Point(6, 59);
            this.GrdMainCategory.MinimumSize = new System.Drawing.Size(100, 57);
            this.GrdMainCategory.Name = "GrdMainCategory";
            this.GrdMainCategory.Rows.Count = 2;
            this.GrdMainCategory.Rows.DefaultSize = 20;
            this.GrdMainCategory.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.GrdMainCategory.Size = new System.Drawing.Size(666, 207);
            this.GrdMainCategory.StyleInfo = resources.GetString("GrdMainCategory.StyleInfo");
            this.GrdMainCategory.TabIndex = 22;
            this.GrdMainCategory.TabStop = false;
            this.GrdMainCategory.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdMainCategory_MouseClick);
            this.GrdMainCategory.MouseDoubleClick += new System.Windows.Forms.MouseEventHandler(this.GrdMainCategory_MouseDoubleClick);
            // 
            // MaterialCategoryMaster
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(684, 448);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Name = "MaterialCategoryMaster";
            this.Tag = "Material Category Master";
            this.Text = "Material Category Master";
            this.Load += new System.EventHandler(this.MaterialCategoryMaster_Load);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMainCategory)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.ComboBox cmbTallyCategory;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label lblTallyCategory;
        private System.Windows.Forms.Label LblItemCategory;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtMaterialType;
        private System.Windows.Forms.TextBox TxtItemCategory;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label lblMaterialType;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdMainCategory;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.TextBox TxtSMainGroupName;
        private System.Windows.Forms.Label LblSMaterialCategory;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TextBox TxtSMainGroupCode;
    }
}