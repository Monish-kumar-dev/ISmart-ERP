namespace SWOT_MFG
{
    partial class FrmBellowsReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBellowsReport));
            this.TbCtrlMacChkMap = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.CmpCustomer = new System.Windows.Forms.ComboBox();
            this.TxtCustomerName = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label41 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtCustomer = new System.Windows.Forms.TextBox();
            this.FlxGrdCustItemMap = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblType = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.TxtTermsType = new System.Windows.Forms.TextBox();
            this.TbCtrlMacChkMap.SuspendLayout();
            this.Add.SuspendLayout();
            this.GrpAdd.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdCustItemMap)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlMacChkMap
            // 
            this.TbCtrlMacChkMap.Controls.Add(this.Add);
            this.TbCtrlMacChkMap.Location = new System.Drawing.Point(3, 0);
            this.TbCtrlMacChkMap.Name = "TbCtrlMacChkMap";
            this.TbCtrlMacChkMap.SelectedIndex = 0;
            this.TbCtrlMacChkMap.Size = new System.Drawing.Size(772, 360);
            this.TbCtrlMacChkMap.TabIndex = 1;
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.GrpAdd);
            this.Add.Location = new System.Drawing.Point(4, 23);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(764, 333);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // GrpAdd
            // 
            this.GrpAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.GrpAdd.Controls.Add(this.CmpCustomer);
            this.GrpAdd.Controls.Add(this.TxtCustomerName);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.label41);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.TxtCustomer);
            this.GrpAdd.Controls.Add(this.FlxGrdCustItemMap);
            this.GrpAdd.Controls.Add(this.LblType);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.TxtTermsType);
            this.GrpAdd.Location = new System.Drawing.Point(4, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(761, 335);
            this.GrpAdd.TabIndex = 1;
            this.GrpAdd.TabStop = false;
            // 
            // CmpCustomer
            // 
            this.CmpCustomer.FormattingEnabled = true;
            this.CmpCustomer.Items.AddRange(new object[] {
            "SIEMENS",
            "VALVES",
            "INDUSTRIAL"});
            this.CmpCustomer.Location = new System.Drawing.Point(508, 20);
            this.CmpCustomer.Name = "CmpCustomer";
            this.CmpCustomer.Size = new System.Drawing.Size(222, 22);
            this.CmpCustomer.TabIndex = 338;
            this.CmpCustomer.SelectedIndexChanged += new System.EventHandler(this.CmpCustomer_SelectedIndexChanged);
            // 
            // TxtCustomerName
            // 
            this.TxtCustomerName.BackColor = System.Drawing.Color.White;
            this.TxtCustomerName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomerName.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustomerName.Location = new System.Drawing.Point(239, 20);
            this.TxtCustomerName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCustomerName.MaxLength = 150;
            this.TxtCustomerName.Name = "TxtCustomerName";
            this.TxtCustomerName.Size = new System.Drawing.Size(187, 22);
            this.TxtCustomerName.TabIndex = 337;
            this.TxtCustomerName.Tag = "";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(432, 63);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 336;
            this.label2.Text = "Press F1 ";
            // 
            // label41
            // 
            this.label41.AutoSize = true;
            this.label41.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label41.ForeColor = System.Drawing.Color.Blue;
            this.label41.Location = new System.Drawing.Point(432, 21);
            this.label41.Name = "label41";
            this.label41.Size = new System.Drawing.Size(56, 15);
            this.label41.TabIndex = 335;
            this.label41.Text = "Press F1 ";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(52, 22);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(67, 14);
            this.label1.TabIndex = 77;
            this.label1.Text = "Customer  :";
            // 
            // TxtCustomer
            // 
            this.TxtCustomer.BackColor = System.Drawing.Color.White;
            this.TxtCustomer.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomer.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustomer.Location = new System.Drawing.Point(125, 20);
            this.TxtCustomer.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCustomer.MaxLength = 150;
            this.TxtCustomer.Name = "TxtCustomer";
            this.TxtCustomer.Size = new System.Drawing.Size(122, 22);
            this.TxtCustomer.TabIndex = 76;
            this.TxtCustomer.Tag = "";
            this.TxtCustomer.DoubleClick += new System.EventHandler(this.TxtCustomer_DoubleClick);
            this.TxtCustomer.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustomer_KeyDown);
            this.TxtCustomer.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustomer_KeyPress);
            // 
            // FlxGrdCustItemMap
            // 
            this.FlxGrdCustItemMap.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlxGrdCustItemMap.BackColor = System.Drawing.Color.LightGray;
            this.FlxGrdCustItemMap.ColumnInfo = resources.GetString("FlxGrdCustItemMap.ColumnInfo");
            this.FlxGrdCustItemMap.Font = new System.Drawing.Font("Calibri", 9F);
            this.FlxGrdCustItemMap.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdCustItemMap.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdCustItemMap.Location = new System.Drawing.Point(13, 106);
            this.FlxGrdCustItemMap.Name = "FlxGrdCustItemMap";
            this.FlxGrdCustItemMap.Rows.Count = 2;
            this.FlxGrdCustItemMap.Rows.DefaultSize = 21;
            this.FlxGrdCustItemMap.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlxGrdCustItemMap.ShowCursor = true;
            this.FlxGrdCustItemMap.Size = new System.Drawing.Size(736, 186);
            this.FlxGrdCustItemMap.StyleInfo = resources.GetString("FlxGrdCustItemMap.StyleInfo");
            this.FlxGrdCustItemMap.TabIndex = 1;
            this.FlxGrdCustItemMap.Tag = "SO";
            this.FlxGrdCustItemMap.Click += new System.EventHandler(this.FlxGrdCustItemMap_Click);
            // 
            // LblType
            // 
            this.LblType.AutoSize = true;
            this.LblType.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblType.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblType.Location = new System.Drawing.Point(25, 63);
            this.LblType.Name = "LblType";
            this.LblType.Size = new System.Drawing.Size(94, 14);
            this.LblType.TabIndex = 10;
            this.LblType.Text = "Work Order No  :";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(888, 425);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(111, 14);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // TxtTermsType
            // 
            this.TxtTermsType.BackColor = System.Drawing.Color.White;
            this.TxtTermsType.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTermsType.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTermsType.Location = new System.Drawing.Point(125, 60);
            this.TxtTermsType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTermsType.MaxLength = 150;
            this.TxtTermsType.Name = "TxtTermsType";
            this.TxtTermsType.Size = new System.Drawing.Size(301, 22);
            this.TxtTermsType.TabIndex = 0;
            this.TxtTermsType.Tag = "";
            this.TxtTermsType.DoubleClick += new System.EventHandler(this.TxtTermsType_DoubleClick);
            this.TxtTermsType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtTermsType_KeyDown);
            this.TxtTermsType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTermsType_KeyPress);
            // 
            // FrmBellowsReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 14F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(772, 365);
            this.Controls.Add(this.TbCtrlMacChkMap);
            this.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmBellowsReport";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Tag = "Bellows Report";
            this.Text = "Bellows ";
            this.Activated += new System.EventHandler(this.FrmTermsCondition_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmTermsCondition_FormClosing);
            this.Load += new System.EventHandler(this.FrmTermsCondition_Load);
            this.TbCtrlMacChkMap.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdCustItemMap)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlMacChkMap;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.Label LblType;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.TextBox TxtTermsType;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdCustItemMap;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtCustomer;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label41;
        private System.Windows.Forms.TextBox TxtCustomerName;
        private System.Windows.Forms.ComboBox CmpCustomer;
    }
}