namespace SWOT_MFG
{
    partial class FrmSubCategory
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSubCategory));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtCostCenterName = new System.Windows.Forms.TextBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.txtSubCatName = new System.Windows.Forms.TextBox();
            this.txtSubCatCode = new System.Windows.Forms.TextBox();
            this.lblSubCatName = new System.Windows.Forms.Label();
            this.lblSubcatCode = new System.Windows.Forms.Label();
            this.TxtCostCenterCode = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.grdSubCatList = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.txtSubCatName1 = new System.Windows.Forms.TextBox();
            this.lblSubCatName1 = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.grdSubCatList)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.TxtCostCenterName);
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.txtSubCatName);
            this.groupBox1.Controls.Add(this.txtSubCatCode);
            this.groupBox1.Controls.Add(this.lblSubCatName);
            this.groupBox1.Controls.Add(this.lblSubcatCode);
            this.groupBox1.Controls.Add(this.TxtCostCenterCode);
            this.groupBox1.Location = new System.Drawing.Point(3, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(622, 129);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Add";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label5.Location = new System.Drawing.Point(306, 58);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(55, 15);
            this.label5.TabIndex = 32;
            this.label5.Text = "Press F1";
            this.label5.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(125, 62);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 14;
            this.label2.Text = "*";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label3.Location = new System.Drawing.Point(492, 91);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(109, 15);
            this.label3.TabIndex = 29;
            this.label3.Text = "* Mandatory Fields";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(16, 60);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(113, 15);
            this.label1.TabIndex = 13;
            this.label1.Text = "Cost Center Name :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label4.Location = new System.Drawing.Point(127, 36);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 28;
            this.label4.Text = "*";
            // 
            // TxtCostCenterName
            // 
            this.TxtCostCenterName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCostCenterName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCostCenterName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCostCenterName.Location = new System.Drawing.Point(140, 60);
            this.TxtCostCenterName.MaxLength = 500;
            this.TxtCostCenterName.Name = "TxtCostCenterName";
            this.TxtCostCenterName.Size = new System.Drawing.Size(162, 21);
            this.TxtCostCenterName.TabIndex = 12;
            this.TxtCostCenterName.Tag = "S Cost Center Name";
            this.TxtCostCenterName.DragDrop += new System.Windows.Forms.DragEventHandler(this.TxtCostCenterName_DragDrop);
            this.TxtCostCenterName.DoubleClick += new System.EventHandler(this.TxtCostCenterName_DoubleClick);
            this.TxtCostCenterName.Enter += new System.EventHandler(this.TxtCostCenterName_Enter);
            this.TxtCostCenterName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCostCenterName_KeyDown);
            this.TxtCostCenterName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCostCenterName_KeyPress);
            this.TxtCostCenterName.Leave += new System.EventHandler(this.TxtCostCenterName_Leave);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(316, 90);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(80, 30);
            this.BtnCancel.TabIndex = 5;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.btnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(234, 90);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(80, 30);
            this.BtnSubmit.TabIndex = 4;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.btnSubmit_Click);
            // 
            // txtSubCatName
            // 
            this.txtSubCatName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSubCatName.Location = new System.Drawing.Point(438, 27);
            this.txtSubCatName.MaxLength = 50;
            this.txtSubCatName.Name = "txtSubCatName";
            this.txtSubCatName.Size = new System.Drawing.Size(162, 21);
            this.txtSubCatName.TabIndex = 3;
            this.txtSubCatName.Validated += new System.EventHandler(this.txtSubCatName_Validated);
            // 
            // txtSubCatCode
            // 
            this.txtSubCatCode.BackColor = System.Drawing.Color.LightGray;
            this.txtSubCatCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSubCatCode.Enabled = false;
            this.txtSubCatCode.Location = new System.Drawing.Point(140, 29);
            this.txtSubCatCode.Name = "txtSubCatCode";
            this.txtSubCatCode.ReadOnly = true;
            this.txtSubCatCode.Size = new System.Drawing.Size(162, 21);
            this.txtSubCatCode.TabIndex = 2;
            // 
            // lblSubCatName
            // 
            this.lblSubCatName.AutoSize = true;
            this.lblSubCatName.Location = new System.Drawing.Point(312, 30);
            this.lblSubCatName.Name = "lblSubCatName";
            this.lblSubCatName.Size = new System.Drawing.Size(123, 15);
            this.lblSubCatName.TabIndex = 1;
            this.lblSubCatName.Text = "Sub Category Name :";
            // 
            // lblSubcatCode
            // 
            this.lblSubcatCode.AutoSize = true;
            this.lblSubcatCode.Location = new System.Drawing.Point(7, 30);
            this.lblSubcatCode.Name = "lblSubcatCode";
            this.lblSubcatCode.Size = new System.Drawing.Size(121, 15);
            this.lblSubcatCode.TabIndex = 0;
            this.lblSubcatCode.Text = " Sub Category Code :";
            // 
            // TxtCostCenterCode
            // 
            this.TxtCostCenterCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCostCenterCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCostCenterCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCostCenterCode.Location = new System.Drawing.Point(141, 60);
            this.TxtCostCenterCode.MaxLength = 500;
            this.TxtCostCenterCode.Name = "TxtCostCenterCode";
            this.TxtCostCenterCode.Size = new System.Drawing.Size(80, 21);
            this.TxtCostCenterCode.TabIndex = 30;
            this.TxtCostCenterCode.Tag = "S Cost Center Name";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.grdSubCatList);
            this.groupBox2.Controls.Add(this.txtSubCatName1);
            this.groupBox2.Controls.Add(this.lblSubCatName1);
            this.groupBox2.Controls.Add(this.LblHelp);
            this.groupBox2.Controls.Add(this.BtnShowAll);
            this.groupBox2.Location = new System.Drawing.Point(3, 135);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(622, 311);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = "Edit";
            // 
            // grdSubCatList
            // 
            this.grdSubCatList.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.grdSubCatList.AllowEditing = false;
            this.grdSubCatList.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.grdSubCatList.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.grdSubCatList.AutoResize = true;
            this.grdSubCatList.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.grdSubCatList.ColumnInfo = resources.GetString("grdSubCatList.ColumnInfo");
            this.grdSubCatList.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.grdSubCatList.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.grdSubCatList.Location = new System.Drawing.Point(9, 55);
            this.grdSubCatList.MinimumSize = new System.Drawing.Size(538, 50);
            this.grdSubCatList.Name = "grdSubCatList";
            this.grdSubCatList.Rows.Count = 2;
            this.grdSubCatList.Rows.DefaultSize = 19;
            this.grdSubCatList.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.grdSubCatList.Size = new System.Drawing.Size(607, 254);
            this.grdSubCatList.TabIndex = 31;
            this.grdSubCatList.TabStop = false;
            this.grdSubCatList.MouseClick += new System.Windows.Forms.MouseEventHandler(this.grdSubCatList_MouseClick);
            // 
            // txtSubCatName1
            // 
            this.txtSubCatName1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSubCatName1.Location = new System.Drawing.Point(182, 23);
            this.txtSubCatName1.MaxLength = 50;
            this.txtSubCatName1.Name = "txtSubCatName1";
            this.txtSubCatName1.Size = new System.Drawing.Size(190, 21);
            this.txtSubCatName1.TabIndex = 3;
            this.txtSubCatName1.TextChanged += new System.EventHandler(this.txtSubCatName1_TextChanged);
            this.txtSubCatName1.DoubleClick += new System.EventHandler(this.txtSubCatName1_DoubleClick);
            this.txtSubCatName1.Enter += new System.EventHandler(this.txtSubCatName1_Enter);
            this.txtSubCatName1.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtSubCatName1_KeyDown);
            this.txtSubCatName1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtSubCatName1_KeyPress);
            this.txtSubCatName1.Leave += new System.EventHandler(this.txtSubCatName1_Leave);
            // 
            // lblSubCatName1
            // 
            this.lblSubCatName1.AutoSize = true;
            this.lblSubCatName1.Location = new System.Drawing.Point(57, 26);
            this.lblSubCatName1.Name = "lblSubCatName1";
            this.lblSubCatName1.Size = new System.Drawing.Size(123, 15);
            this.lblSubCatName1.TabIndex = 2;
            this.lblSubCatName1.Text = "Sub Category Name :";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.LblHelp.Location = new System.Drawing.Point(375, 26);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(55, 15);
            this.LblHelp.TabIndex = 30;
            this.LblHelp.Text = "Press F1";
            this.LblHelp.Visible = false;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = global::ISmart.Properties.Resources.ButtonBackgroundImage;
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(496, 19);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(80, 30);
            this.BtnShowAll.TabIndex = 1;
            this.BtnShowAll.Text = "Sho&w All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmSubCategory
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(635, 458);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSubCategory";
            this.Text = "SubCategory";
            this.Activated += new System.EventHandler(this.FrmSubCategory_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmSubCategory_FormClosing);
            this.Load += new System.EventHandler(this.SubCategory_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmSubCategory_KeyPress);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.grdSubCatList)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox txtSubCatName;
        private System.Windows.Forms.TextBox txtSubCatCode;
        private System.Windows.Forms.Label lblSubCatName;
        private System.Windows.Forms.Label lblSubcatCode;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TextBox txtSubCatName1;
        private System.Windows.Forms.Label lblSubCatName1;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label LblHelp;
        private C1.Win.C1FlexGrid.C1FlexGrid grdSubCatList;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtCostCenterName;
        private System.Windows.Forms.TextBox TxtCostCenterCode;
        private System.Windows.Forms.Label label5;
    }
}