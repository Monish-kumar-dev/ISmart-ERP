namespace SWOT_MFG
{
    partial class FrmCostCenter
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCostCenter));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.tbcCostCenter = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.LblRowIns = new System.Windows.Forms.Label();
            this.lblHelpp = new System.Windows.Forms.Label();
            this.lbl_ApplicableUsers = new System.Windows.Forms.Label();
            this.gridSubCost = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label9 = new System.Windows.Forms.Label();
            this.ChkListCat = new System.Windows.Forms.CheckedListBox();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.HelpL6 = new System.Windows.Forms.Label();
            this.LblCategoryName = new System.Windows.Forms.Label();
            this.lblSubCatName = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.txtStateName = new System.Windows.Forms.TextBox();
            this.LblF1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtCostCenterName = new System.Windows.Forms.TextBox();
            this.LblLocation = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.TxtCostCenterCode = new System.Windows.Forms.TextBox();
            this.LblDepartmentName = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.txtStateCode = new System.Windows.Forms.TextBox();
            this.txtSubCatName = new System.Windows.Forms.TextBox();
            this.txtSubCatCode = new System.Windows.Forms.TextBox();
            this.TxtCostCategoryName = new System.Windows.Forms.TextBox();
            this.TxtCostCategoryCode = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.BtnProcess1 = new System.Windows.Forms.Button();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtSSubCatName = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtSCostCateName = new System.Windows.Forms.TextBox();
            this.LblSCostCenterCode = new System.Windows.Forms.Label();
            this.GrdCostCenter = new SWOT_MFG.DataGridViewEx();
            this.TxtSCostCenterCode = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DepartmentName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.tbcCostCenter.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.gridSubCost)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCostCenter)).BeginInit();
            this.SuspendLayout();
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.FillWeight = 44.44698F;
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.ToolTipText = "Edit";
            this.dataGridViewImageColumn1.Width = 56;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.FillWeight = 57.27144F;
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.ToolTipText = "Delete";
            this.dataGridViewImageColumn2.Width = 73;
            // 
            // tbcCostCenter
            // 
            this.tbcCostCenter.Controls.Add(this.Add);
            this.tbcCostCenter.Controls.Add(this.Edit);
            this.tbcCostCenter.Location = new System.Drawing.Point(0, -2);
            this.tbcCostCenter.Name = "tbcCostCenter";
            this.tbcCostCenter.SelectedIndex = 0;
            this.tbcCostCenter.Size = new System.Drawing.Size(981, 515);
            this.tbcCostCenter.TabIndex = 0;
            this.tbcCostCenter.SelectedIndexChanged += new System.EventHandler(this.tbcCostCenter_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.Controls.Add(this.LblDelRow);
            this.Add.Controls.Add(this.LblRowIns);
            this.Add.Controls.Add(this.lblHelpp);
            this.Add.Controls.Add(this.lbl_ApplicableUsers);
            this.Add.Controls.Add(this.gridSubCost);
            this.Add.Controls.Add(this.label9);
            this.Add.Controls.Add(this.ChkListCat);
            this.Add.Controls.Add(this.label6);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.HelpL6);
            this.Add.Controls.Add(this.LblCategoryName);
            this.Add.Controls.Add(this.lblSubCatName);
            this.Add.Controls.Add(this.TxtLocationName);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.txtStateName);
            this.Add.Controls.Add(this.LblF1);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtCostCenterName);
            this.Add.Controls.Add(this.LblLocation);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.TxtLocationCode);
            this.Add.Controls.Add(this.TxtCostCenterCode);
            this.Add.Controls.Add(this.LblDepartmentName);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.txtStateCode);
            this.Add.Controls.Add(this.txtSubCatName);
            this.Add.Controls.Add(this.txtSubCatCode);
            this.Add.Controls.Add(this.TxtCostCategoryName);
            this.Add.Controls.Add(this.TxtCostCategoryCode);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(973, 487);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.UseVisualStyleBackColor = true;
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.BackColor = System.Drawing.Color.Transparent;
            this.LblDelRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(528, 142);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(131, 15);
            this.LblDelRow.TabIndex = 293;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            this.LblDelRow.Visible = false;
            // 
            // LblRowIns
            // 
            this.LblRowIns.AutoSize = true;
            this.LblRowIns.BackColor = System.Drawing.Color.Transparent;
            this.LblRowIns.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowIns.ForeColor = System.Drawing.Color.Blue;
            this.LblRowIns.Location = new System.Drawing.Point(757, 142);
            this.LblRowIns.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblRowIns.Name = "LblRowIns";
            this.LblRowIns.Size = new System.Drawing.Size(129, 15);
            this.LblRowIns.TabIndex = 292;
            this.LblRowIns.Text = "Press F3 To Insert Row";
            this.LblRowIns.Visible = false;
            // 
            // lblHelpp
            // 
            this.lblHelpp.AutoSize = true;
            this.lblHelpp.BackColor = System.Drawing.Color.Transparent;
            this.lblHelpp.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelpp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelpp.Location = new System.Drawing.Point(380, 142);
            this.lblHelpp.Name = "lblHelpp";
            this.lblHelpp.Size = new System.Drawing.Size(56, 15);
            this.lblHelpp.TabIndex = 291;
            this.lblHelpp.Text = "Press F1 ";
            this.lblHelpp.Visible = false;
            // 
            // lbl_ApplicableUsers
            // 
            this.lbl_ApplicableUsers.AutoSize = true;
            this.lbl_ApplicableUsers.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbl_ApplicableUsers.ForeColor = System.Drawing.SystemColors.ControlText;
            this.lbl_ApplicableUsers.Location = new System.Drawing.Point(265, 133);
            this.lbl_ApplicableUsers.Name = "lbl_ApplicableUsers";
            this.lbl_ApplicableUsers.Size = new System.Drawing.Size(102, 15);
            this.lbl_ApplicableUsers.TabIndex = 290;
            this.lbl_ApplicableUsers.Text = "Applicable Users:";
            // 
            // gridSubCost
            // 
            this.gridSubCost.AutoResize = true;
            this.gridSubCost.ColumnInfo = resources.GetString("gridSubCost.ColumnInfo");
            this.gridSubCost.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.gridSubCost.Location = new System.Drawing.Point(253, 160);
            this.gridSubCost.MinimumSize = new System.Drawing.Size(538, 50);
            this.gridSubCost.Name = "gridSubCost";
            this.gridSubCost.Rows.Count = 2;
            this.gridSubCost.Rows.DefaultSize = 20;
            this.gridSubCost.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.gridSubCost.Size = new System.Drawing.Size(706, 263);
            this.gridSubCost.StyleInfo = resources.GetString("gridSubCost.StyleInfo");
            this.gridSubCost.TabIndex = 289;
            this.gridSubCost.TabStop = false;
            this.gridSubCost.Enter += new System.EventHandler(this.gridSubCost_Enter);
            this.gridSubCost.KeyDown += new System.Windows.Forms.KeyEventHandler(this.gridSubCost_KeyDown);
            this.gridSubCost.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.gridSubCost_KeyPress);
            this.gridSubCost.Leave += new System.EventHandler(this.gridSubCost_Leave);
            this.gridSubCost.MouseDoubleClick += new System.Windows.Forms.MouseEventHandler(this.gridSubCost_MouseDoubleClick);
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label9.Location = new System.Drawing.Point(37, 133);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(120, 15);
            this.label9.TabIndex = 288;
            this.label9.Text = "Applicable Location :";
            // 
            // ChkListCat
            // 
            this.ChkListCat.FormattingEnabled = true;
            this.ChkListCat.Location = new System.Drawing.Point(35, 159);
            this.ChkListCat.Name = "ChkListCat";
            this.ChkListCat.Size = new System.Drawing.Size(205, 260);
            this.ChkListCat.TabIndex = 287;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(159, 70);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(12, 15);
            this.label6.TabIndex = 286;
            this.label6.Text = "*";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(708, 74);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(12, 15);
            this.label5.TabIndex = 285;
            this.label5.Text = "*";
            // 
            // HelpL6
            // 
            this.HelpL6.AutoSize = true;
            this.HelpL6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.HelpL6.ForeColor = System.Drawing.Color.Blue;
            this.HelpL6.Location = new System.Drawing.Point(878, 71);
            this.HelpL6.Name = "HelpL6";
            this.HelpL6.Size = new System.Drawing.Size(55, 15);
            this.HelpL6.TabIndex = 282;
            this.HelpL6.Text = "Press F1";
            this.HelpL6.Visible = false;
            // 
            // LblCategoryName
            // 
            this.LblCategoryName.AutoSize = true;
            this.LblCategoryName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCategoryName.Location = new System.Drawing.Point(37, 67);
            this.LblCategoryName.Name = "LblCategoryName";
            this.LblCategoryName.Size = new System.Drawing.Size(125, 15);
            this.LblCategoryName.TabIndex = 281;
            this.LblCategoryName.Text = "Cost Category Name :";
            // 
            // lblSubCatName
            // 
            this.lblSubCatName.AutoSize = true;
            this.lblSubCatName.Location = new System.Drawing.Point(590, 70);
            this.lblSubCatName.Name = "lblSubCatName";
            this.lblSubCatName.Size = new System.Drawing.Size(123, 15);
            this.lblSubCatName.TabIndex = 280;
            this.lblSubCatName.Text = "Sub Category Name :";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Location = new System.Drawing.Point(268, 15);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(175, 21);
            this.TxtLocationName.TabIndex = 279;
            this.TxtLocationName.TabStop = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(159, 99);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 277;
            this.label3.Text = "*";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label4.Location = new System.Drawing.Point(84, 95);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(78, 15);
            this.label4.TabIndex = 276;
            this.label4.Text = "State Name :";
            // 
            // txtStateName
            // 
            this.txtStateName.BackColor = System.Drawing.SystemColors.Window;
            this.txtStateName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtStateName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtStateName.Location = new System.Drawing.Point(172, 95);
            this.txtStateName.MaxLength = 500;
            this.txtStateName.Name = "txtStateName";
            this.txtStateName.ReadOnly = true;
            this.txtStateName.Size = new System.Drawing.Size(170, 21);
            this.txtStateName.TabIndex = 263;
            this.txtStateName.Tag = "S State Name";
            this.txtStateName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtStateName_KeyDown);
            this.txtStateName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtStateName_KeyPress);
            // 
            // LblF1
            // 
            this.LblF1.AutoSize = true;
            this.LblF1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF1.ForeColor = System.Drawing.Color.Blue;
            this.LblF1.Location = new System.Drawing.Point(447, 18);
            this.LblF1.Name = "LblF1";
            this.LblF1.Size = new System.Drawing.Size(55, 15);
            this.LblF1.TabIndex = 275;
            this.LblF1.Text = "Press F1";
            this.LblF1.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(708, 46);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 274;
            this.label2.Text = "*";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(600, 44);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(113, 15);
            this.label1.TabIndex = 273;
            this.label1.Text = "Cost Center Name :";
            // 
            // TxtCostCenterName
            // 
            this.TxtCostCenterName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCostCenterName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCostCenterName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCostCenterName.Location = new System.Drawing.Point(721, 42);
            this.TxtCostCenterName.MaxLength = 500;
            this.TxtCostCenterName.Name = "TxtCostCenterName";
            this.TxtCostCenterName.Size = new System.Drawing.Size(154, 21);
            this.TxtCostCenterName.TabIndex = 267;
            this.TxtCostCenterName.Tag = "S Cost Center Name";
            this.TxtCostCenterName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCostCenterName_KeyPress);
            this.TxtCostCenterName.Validated += new System.EventHandler(this.TxtCostCenterName_Validated);
            // 
            // LblLocation
            // 
            this.LblLocation.AutoSize = true;
            this.LblLocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocation.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblLocation.Location = new System.Drawing.Point(102, 15);
            this.LblLocation.Name = "LblLocation";
            this.LblLocation.Size = new System.Drawing.Size(60, 15);
            this.LblLocation.TabIndex = 264;
            this.LblLocation.Text = "Location :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(408, 445);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 269;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(820, 515);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 272;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(172, 15);
            this.TxtLocationCode.MaxLength = 500;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(98, 21);
            this.TxtLocationCode.TabIndex = 261;
            this.TxtLocationCode.Tag = "S Cost Category ";
            this.TxtLocationCode.TextChanged += new System.EventHandler(this.TxtCostCategory_TextChanged);
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtCostCategory_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtCostCategory_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCostCategory_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCostCategory_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtCostCategory_Leave);
            // 
            // TxtCostCenterCode
            // 
            this.TxtCostCenterCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCostCenterCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCostCenterCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCostCenterCode.Location = new System.Drawing.Point(172, 42);
            this.TxtCostCenterCode.MaxLength = 25;
            this.TxtCostCenterCode.Name = "TxtCostCenterCode";
            this.TxtCostCenterCode.Size = new System.Drawing.Size(110, 21);
            this.TxtCostCenterCode.TabIndex = 262;
            this.TxtCostCenterCode.Tag = "S Cost Category Code";
            this.TxtCostCenterCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCostCenterCode_KeyDown);
            this.TxtCostCenterCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCostCenterCode_KeyPress);
            this.TxtCostCenterCode.Validated += new System.EventHandler(this.TxtCostCenterCode_Validated);
            // 
            // LblDepartmentName
            // 
            this.LblDepartmentName.AutoSize = true;
            this.LblDepartmentName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDepartmentName.Location = new System.Drawing.Point(54, 42);
            this.LblDepartmentName.Name = "LblDepartmentName";
            this.LblDepartmentName.Size = new System.Drawing.Size(108, 15);
            this.LblDepartmentName.TabIndex = 268;
            this.LblDepartmentName.Text = "Cost Center Code :";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(159, 19);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 266;
            this.LblS1.Text = "*";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(159, 46);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 270;
            this.LblS2.Text = "*";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(508, 445);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 271;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // txtStateCode
            // 
            this.txtStateCode.BackColor = System.Drawing.SystemColors.Window;
            this.txtStateCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtStateCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtStateCode.Location = new System.Drawing.Point(172, 95);
            this.txtStateCode.MaxLength = 500;
            this.txtStateCode.Name = "txtStateCode";
            this.txtStateCode.Size = new System.Drawing.Size(170, 21);
            this.txtStateCode.TabIndex = 278;
            this.txtStateCode.Tag = "";
            this.txtStateCode.Visible = false;
            // 
            // txtSubCatName
            // 
            this.txtSubCatName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSubCatName.Location = new System.Drawing.Point(721, 68);
            this.txtSubCatName.MaxLength = 50;
            this.txtSubCatName.Name = "txtSubCatName";
            this.txtSubCatName.Size = new System.Drawing.Size(155, 21);
            this.txtSubCatName.TabIndex = 265;
            this.txtSubCatName.Tag = "S SubCategory Name";
            this.txtSubCatName.DoubleClick += new System.EventHandler(this.txtSubCatName_DoubleClick);
            this.txtSubCatName.Enter += new System.EventHandler(this.txtSubCatName_Enter);
            this.txtSubCatName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtSubCatName_KeyDown);
            this.txtSubCatName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtSubCatName_KeyPress);
            this.txtSubCatName.Leave += new System.EventHandler(this.txtSubCatName_Leave);
            // 
            // txtSubCatCode
            // 
            this.txtSubCatCode.BackColor = System.Drawing.Color.LightGray;
            this.txtSubCatCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSubCatCode.Enabled = false;
            this.txtSubCatCode.Location = new System.Drawing.Point(721, 68);
            this.txtSubCatCode.Name = "txtSubCatCode";
            this.txtSubCatCode.ReadOnly = true;
            this.txtSubCatCode.Size = new System.Drawing.Size(99, 21);
            this.txtSubCatCode.TabIndex = 283;
            // 
            // TxtCostCategoryName
            // 
            this.TxtCostCategoryName.BackColor = System.Drawing.Color.LightGray;
            this.TxtCostCategoryName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCostCategoryName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCostCategoryName.Location = new System.Drawing.Point(172, 67);
            this.TxtCostCategoryName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCostCategoryName.MaxLength = 500;
            this.TxtCostCategoryName.Name = "TxtCostCategoryName";
            this.TxtCostCategoryName.ReadOnly = true;
            this.TxtCostCategoryName.Size = new System.Drawing.Size(170, 21);
            this.TxtCostCategoryName.TabIndex = 260;
            this.TxtCostCategoryName.TabStop = false;
            this.TxtCostCategoryName.Tag = "";
            this.TxtCostCategoryName.DoubleClick += new System.EventHandler(this.TxtCostCategoryName_DoubleClick);
            this.TxtCostCategoryName.Enter += new System.EventHandler(this.TxtCostCategoryName_Enter);
            this.TxtCostCategoryName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCostCategoryName_KeyDown);
            this.TxtCostCategoryName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCostCategoryName_KeyPress);
            this.TxtCostCategoryName.Leave += new System.EventHandler(this.TxtCostCategoryName_Leave);
            // 
            // TxtCostCategoryCode
            // 
            this.TxtCostCategoryCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCostCategoryCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCostCategoryCode.Location = new System.Drawing.Point(172, 67);
            this.TxtCostCategoryCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCostCategoryCode.MaxLength = 50;
            this.TxtCostCategoryCode.Name = "TxtCostCategoryCode";
            this.TxtCostCategoryCode.ReadOnly = true;
            this.TxtCostCategoryCode.Size = new System.Drawing.Size(110, 21);
            this.TxtCostCategoryCode.TabIndex = 284;
            this.TxtCostCategoryCode.TabStop = false;
            this.TxtCostCategoryCode.Tag = "";
            // 
            // Edit
            // 
            this.Edit.Controls.Add(this.BtnProcess1);
            this.Edit.Controls.Add(this.label8);
            this.Edit.Controls.Add(this.TxtSSubCatName);
            this.Edit.Controls.Add(this.label7);
            this.Edit.Controls.Add(this.TxtSCostCateName);
            this.Edit.Controls.Add(this.LblSCostCenterCode);
            this.Edit.Controls.Add(this.GrdCostCenter);
            this.Edit.Controls.Add(this.TxtSCostCenterCode);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(973, 487);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            this.Edit.UseVisualStyleBackColor = true;
            this.Edit.Click += new System.EventHandler(this.tabPage2_Click);
            // 
            // BtnProcess1
            // 
            this.BtnProcess1.BackColor = System.Drawing.Color.White;
            this.BtnProcess1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess1.BackgroundImage")));
            this.BtnProcess1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess1.ForeColor = System.Drawing.Color.White;
            this.BtnProcess1.Location = new System.Drawing.Point(702, 7);
            this.BtnProcess1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess1.Name = "BtnProcess1";
            this.BtnProcess1.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess1.TabIndex = 31;
            this.BtnProcess1.Text = "&Get";
            this.BtnProcess1.UseVisualStyleBackColor = false;
            this.BtnProcess1.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(391, 35);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(123, 15);
            this.label8.TabIndex = 33;
            this.label8.Text = "Sub Category Name :";
            // 
            // TxtSSubCatName
            // 
            this.TxtSSubCatName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSSubCatName.Location = new System.Drawing.Point(515, 33);
            this.TxtSSubCatName.MaxLength = 50;
            this.TxtSSubCatName.Name = "TxtSSubCatName";
            this.TxtSSubCatName.Size = new System.Drawing.Size(155, 21);
            this.TxtSSubCatName.TabIndex = 29;
            this.TxtSSubCatName.DoubleClick += new System.EventHandler(this.TxtSSubCatName_DoubleClick);
            this.TxtSSubCatName.Enter += new System.EventHandler(this.TxtSSubCatName_Enter);
            this.TxtSSubCatName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSSubCatName_KeyDown);
            this.TxtSSubCatName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSSubCatName_KeyPress);
            this.TxtSSubCatName.Leave += new System.EventHandler(this.TxtSSubCatName_Leave);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(390, 9);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(125, 15);
            this.label7.TabIndex = 32;
            this.label7.Text = "Cost Category Name :";
            // 
            // TxtSCostCateName
            // 
            this.TxtSCostCateName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSCostCateName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSCostCateName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSCostCateName.Location = new System.Drawing.Point(516, 7);
            this.TxtSCostCateName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSCostCateName.MaxLength = 500;
            this.TxtSCostCateName.Name = "TxtSCostCateName";
            this.TxtSCostCateName.Size = new System.Drawing.Size(154, 21);
            this.TxtSCostCateName.TabIndex = 28;
            this.TxtSCostCateName.Tag = "";
            this.TxtSCostCateName.DoubleClick += new System.EventHandler(this.TxtSCostCateName_DoubleClick);
            this.TxtSCostCateName.Enter += new System.EventHandler(this.TxtSCostCateName_Enter);
            this.TxtSCostCateName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSCostCateName_KeyDown);
            this.TxtSCostCateName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSCostCateName_KeyPress);
            this.TxtSCostCateName.Leave += new System.EventHandler(this.TxtSCostCateName_Leave);
            // 
            // LblSCostCenterCode
            // 
            this.LblSCostCenterCode.AutoSize = true;
            this.LblSCostCenterCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSCostCenterCode.Location = new System.Drawing.Point(21, 8);
            this.LblSCostCenterCode.Name = "LblSCostCenterCode";
            this.LblSCostCenterCode.Size = new System.Drawing.Size(108, 15);
            this.LblSCostCenterCode.TabIndex = 26;
            this.LblSCostCenterCode.Text = "Cost Center Code :";
            // 
            // GrdCostCenter
            // 
            this.GrdCostCenter.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdCostCenter.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdCostCenter.ColumnHeadersHeight = 40;
            this.GrdCostCenter.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdCostCenter.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentCode,
            this.DepartmentName,
            this.Column1,
            this.Column2,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdCostCenter.GridColor = System.Drawing.Color.Black;
            this.GrdCostCenter.Location = new System.Drawing.Point(65, 75);
            this.GrdCostCenter.Name = "GrdCostCenter";
            this.GrdCostCenter.RowHeadersWidth = 70;
            this.GrdCostCenter.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdCostCenter.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdCostCenter.Size = new System.Drawing.Size(796, 328);
            this.GrdCostCenter.TabIndex = 25;
            this.GrdCostCenter.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdCostCenter_CellContentClick);
            this.GrdCostCenter.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdCostCenter_RowsAdded);
            this.GrdCostCenter.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdCostCenter_RowsRemoved);
            // 
            // TxtSCostCenterCode
            // 
            this.TxtSCostCenterCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSCostCenterCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSCostCenterCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSCostCenterCode.Location = new System.Drawing.Point(132, 6);
            this.TxtSCostCenterCode.MaxLength = 50;
            this.TxtSCostCenterCode.Name = "TxtSCostCenterCode";
            this.TxtSCostCenterCode.Size = new System.Drawing.Size(138, 21);
            this.TxtSCostCenterCode.TabIndex = 27;
            this.TxtSCostCenterCode.Tag = "";
            this.TxtSCostCenterCode.TextChanged += new System.EventHandler(this.TxtSCostCenterCode_TextChanged);
            this.TxtSCostCenterCode.DoubleClick += new System.EventHandler(this.TxtSCostCenterCode_DoubleClick);
            this.TxtSCostCenterCode.Enter += new System.EventHandler(this.TxtSCostCenterCode_Enter);
            this.TxtSCostCenterCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSCostCenterCode_KeyDown);
            this.TxtSCostCenterCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSCostCenterCode_KeyPress);
            this.TxtSCostCenterCode.Leave += new System.EventHandler(this.TxtSCostCenterCode_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(808, 7);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 30;
            this.BtnShowAll.Text = "Sho&w All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // DepartmentCode
            // 
            this.DepartmentCode.DataPropertyName = "CostCenterCode";
            this.DepartmentCode.FillWeight = 118.3432F;
            this.DepartmentCode.HeaderText = "Cost Center Code";
            this.DepartmentCode.Name = "DepartmentCode";
            this.DepartmentCode.ReadOnly = true;
            this.DepartmentCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // DepartmentName
            // 
            this.DepartmentName.DataPropertyName = "CostCenterName";
            this.DepartmentName.FillWeight = 179.9384F;
            this.DepartmentName.HeaderText = "Cost Center Name";
            this.DepartmentName.Name = "DepartmentName";
            this.DepartmentName.ReadOnly = true;
            this.DepartmentName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentName.Width = 150;
            // 
            // Column1
            // 
            this.Column1.DataPropertyName = "CostCategoryName";
            this.Column1.HeaderText = "CostCategoryName";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.Width = 150;
            // 
            // Column2
            // 
            this.Column2.DataPropertyName = "SubCatName";
            this.Column2.HeaderText = "SubCatName";
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            this.Column2.Width = 150;
            // 
            // GrdEdit
            // 
            this.GrdEdit.FillWeight = 44.44698F;
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEdit.ToolTipText = "Edit";
            this.GrdEdit.Width = 80;
            // 
            // GrdDelete
            // 
            this.GrdDelete.FillWeight = 57.27144F;
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDelete.ToolTipText = "Delete";
            this.GrdDelete.Width = 80;
            // 
            // FrmCostCenter
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(979, 512);
            this.Controls.Add(this.tbcCostCenter);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCostCenter";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Cost Center";
            this.Activated += new System.EventHandler(this.FrmCostCenter_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCostCenter_FormClosing);
            this.Load += new System.EventHandler(this.FrmCostCenter_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmCostCenter_KeyPress);
            this.tbcCostCenter.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.gridSubCost)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCostCenter)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.TabControl tbcCostCenter;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.CheckedListBox ChkListCat;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label HelpL6;
        private System.Windows.Forms.Label LblCategoryName;
        private System.Windows.Forms.Label lblSubCatName;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox txtStateName;
        private System.Windows.Forms.Label LblF1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtCostCenterName;
        private System.Windows.Forms.Label LblLocation;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.TextBox TxtCostCenterCode;
        private System.Windows.Forms.Label LblDepartmentName;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TextBox txtStateCode;
        private System.Windows.Forms.TextBox txtSubCatName;
        private System.Windows.Forms.TextBox txtSubCatCode;
        private System.Windows.Forms.TextBox TxtCostCategoryName;
        private System.Windows.Forms.TextBox TxtCostCategoryCode;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnProcess1;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox TxtSSubCatName;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.TextBox TxtSCostCateName;
        private System.Windows.Forms.Label LblSCostCenterCode;
        private DataGridViewEx GrdCostCenter;
        private System.Windows.Forms.TextBox TxtSCostCenterCode;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label lbl_ApplicableUsers;
        private C1.Win.C1FlexGrid.C1FlexGrid gridSubCost;
        private System.Windows.Forms.Label lblHelpp;
        private System.Windows.Forms.Label LblDelRow;
        private System.Windows.Forms.Label LblRowIns;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentName;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}