namespace SWOT_MFG
{
    partial class FrmMainGroupMaster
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMainGroupMaster));
            this.LblMainGrpCode = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtMainGroupName = new System.Windows.Forms.TextBox();
            this.TxtMainGroupCode = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.label4 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.LblMainGrpName = new System.Windows.Forms.Label();
            this.chkBankSt = new System.Windows.Forms.CheckBox();
            this.TxtSMainGroupCode = new System.Windows.Forms.TextBox();
            this.LblSMainGroupCode = new System.Windows.Forms.Label();
            this.TxtSMainGroupName = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.button2 = new System.Windows.Forms.Button();
            this.CmbPageSize = new System.Windows.Forms.ComboBox();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.Page = new System.Windows.Forms.Label();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnGo = new System.Windows.Forms.Button();
            this.TxtPageNo = new System.Windows.Forms.TextBox();
            this.lblPageDesc = new System.Windows.Forms.Label();
            this.GrdMainGroup = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMainGroup)).BeginInit();
            this.SuspendLayout();
            // 
            // LblMainGrpCode
            // 
            resources.ApplyResources(this.LblMainGrpCode, "LblMainGrpCode");
            this.LblMainGrpCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblMainGrpCode.Name = "LblMainGrpCode";
            // 
            // label2
            // 
            resources.ApplyResources(this.label2, "label2");
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Name = "label2";
            // 
            // TxtMainGroupName
            // 
            this.TxtMainGroupName.BackColor = System.Drawing.Color.White;
            this.TxtMainGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.TxtMainGroupName, "TxtMainGroupName");
            this.TxtMainGroupName.Name = "TxtMainGroupName";
            this.TxtMainGroupName.Tag = "S Main Group Name";
            this.TxtMainGroupName.Enter += new System.EventHandler(this.TxtMainGroupName_Enter);
            this.TxtMainGroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMainGroupName_KeyPress);
            this.TxtMainGroupName.Validated += new System.EventHandler(this.TxtMainGroupName_Validated);
            // 
            // TxtMainGroupCode
            // 
            this.TxtMainGroupCode.BackColor = System.Drawing.Color.White;
            this.TxtMainGroupCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.TxtMainGroupCode, "TxtMainGroupCode");
            this.TxtMainGroupCode.Name = "TxtMainGroupCode";
            this.TxtMainGroupCode.Tag = "S Main Group Code";
            this.TxtMainGroupCode.Click += new System.EventHandler(this.TxtMainGroupCode_Click);
            this.TxtMainGroupCode.Enter += new System.EventHandler(this.TxtMainGroupCode_Enter);
            this.TxtMainGroupCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMainGroupCode_KeyPress);
            this.TxtMainGroupCode.Validated += new System.EventHandler(this.TxtMainGroupCode_Validated);
            // 
            // label3
            // 
            resources.ApplyResources(this.label3, "label3");
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Name = "label3";
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.LblMainGrpCode);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.TxtMainGroupName);
            this.GrpAdd.Controls.Add(this.TxtMainGroupCode);
            this.GrpAdd.Controls.Add(this.label3);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.label4);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.LblMainGrpName);
            this.GrpAdd.Controls.Add(this.chkBankSt);
            resources.ApplyResources(this.GrpAdd, "GrpAdd");
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.TabStop = false;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            resources.ApplyResources(this.BtnSubmit, "BtnSubmit");
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // label4
            // 
            resources.ApplyResources(this.label4, "label4");
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Name = "label4";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            resources.ApplyResources(this.BtnCancel, "BtnCancel");
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // LblMainGrpName
            // 
            resources.ApplyResources(this.LblMainGrpName, "LblMainGrpName");
            this.LblMainGrpName.Name = "LblMainGrpName";
            // 
            // chkBankSt
            // 
            resources.ApplyResources(this.chkBankSt, "chkBankSt");
            this.chkBankSt.Name = "chkBankSt";
            this.chkBankSt.UseVisualStyleBackColor = true;
            // 
            // TxtSMainGroupCode
            // 
            this.TxtSMainGroupCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSMainGroupCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.TxtSMainGroupCode, "TxtSMainGroupCode");
            this.TxtSMainGroupCode.Name = "TxtSMainGroupCode";
            this.TxtSMainGroupCode.TextChanged += new System.EventHandler(this.TxtSMainGroupCode_TextChanged);
            this.TxtSMainGroupCode.DoubleClick += new System.EventHandler(this.TxtSMainGroupCode_DoubleClick);
            this.TxtSMainGroupCode.Enter += new System.EventHandler(this.TxtSMainGroupCode_Enter);
            this.TxtSMainGroupCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSMainGroupCode_KeyDown);
            this.TxtSMainGroupCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSMainGroupCode_KeyPress);
            this.TxtSMainGroupCode.Leave += new System.EventHandler(this.TxtSMainGroupCode_Leave);
            // 
            // LblSMainGroupCode
            // 
            resources.ApplyResources(this.LblSMainGroupCode, "LblSMainGroupCode");
            this.LblSMainGroupCode.Name = "LblSMainGroupCode";
            // 
            // TxtSMainGroupName
            // 
            this.TxtSMainGroupName.BackColor = System.Drawing.Color.LightGray;
            this.TxtSMainGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.TxtSMainGroupName, "TxtSMainGroupName");
            this.TxtSMainGroupName.Name = "TxtSMainGroupName";
            this.TxtSMainGroupName.ReadOnly = true;
            this.TxtSMainGroupName.TabStop = false;
            // 
            // label5
            // 
            resources.ApplyResources(this.label5, "label5");
            this.label5.Name = "label5";
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.button2);
            this.GrpEdit.Controls.Add(this.CmbPageSize);
            this.GrpEdit.Controls.Add(this.groupBox1);
            this.GrpEdit.Controls.Add(this.GrdMainGroup);
            this.GrpEdit.Controls.Add(this.label5);
            this.GrpEdit.Controls.Add(this.TxtSMainGroupName);
            this.GrpEdit.Controls.Add(this.LblSMainGroupCode);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.TxtSMainGroupCode);
            resources.ApplyResources(this.GrpEdit, "GrpEdit");
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.TabStop = false;
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.White;
            resources.ApplyResources(this.button2, "button2");
            this.button2.ForeColor = System.Drawing.Color.White;
            this.button2.Name = "button2";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // CmbPageSize
            // 
            this.CmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPageSize.FormattingEnabled = true;
            this.CmbPageSize.Items.AddRange(new object[] {
            resources.GetString("CmbPageSize.Items"),
            resources.GetString("CmbPageSize.Items1"),
            resources.GetString("CmbPageSize.Items2"),
            resources.GetString("CmbPageSize.Items3"),
            resources.GetString("CmbPageSize.Items4")});
            resources.ApplyResources(this.CmbPageSize, "CmbPageSize");
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.SelectedIndexChanged += new System.EventHandler(this.CmbPageSize_SelectedIndexChanged);
            // 
            // groupBox1
            // 
            resources.ApplyResources(this.groupBox1, "groupBox1");
            this.groupBox1.Controls.Add(this.Page);
            this.groupBox1.Controls.Add(this.BtnPrevious);
            this.groupBox1.Controls.Add(this.BtnFirst);
            this.groupBox1.Controls.Add(this.BtnNext);
            this.groupBox1.Controls.Add(this.BtnLast);
            this.groupBox1.Controls.Add(this.BtnGo);
            this.groupBox1.Controls.Add(this.TxtPageNo);
            this.groupBox1.Controls.Add(this.lblPageDesc);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.TabStop = false;
            // 
            // Page
            // 
            resources.ApplyResources(this.Page, "Page");
            this.Page.Name = "Page";
            // 
            // BtnPrevious
            // 
            resources.ApplyResources(this.BtnPrevious, "BtnPrevious");
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnFirst_Click);
            // 
            // BtnFirst
            // 
            resources.ApplyResources(this.BtnFirst, "BtnFirst");
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.UseVisualStyleBackColor = true;
            this.BtnFirst.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // BtnNext
            // 
            resources.ApplyResources(this.BtnNext, "BtnNext");
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.UseVisualStyleBackColor = true;
            this.BtnNext.Click += new System.EventHandler(this.BtnNext_Click);
            // 
            // BtnLast
            // 
            resources.ApplyResources(this.BtnLast, "BtnLast");
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnGo
            // 
            resources.ApplyResources(this.BtnGo, "BtnGo");
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.UseVisualStyleBackColor = true;
            this.BtnGo.Click += new System.EventHandler(this.BtnGo_Click);
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.TxtPageNo, "TxtPageNo");
            this.TxtPageNo.Name = "TxtPageNo";
            this.TxtPageNo.TextChanged += new System.EventHandler(this.TxtPageNo_TextChanged);
            this.TxtPageNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPageNo_KeyPress);
            this.TxtPageNo.Validated += new System.EventHandler(this.TxtPageNo_Validated);
            // 
            // lblPageDesc
            // 
            resources.ApplyResources(this.lblPageDesc, "lblPageDesc");
            this.lblPageDesc.Name = "lblPageDesc";
            // 
            // GrdMainGroup
            // 
            this.GrdMainGroup.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdMainGroup.AllowEditing = false;
            this.GrdMainGroup.AutoGenerateColumns = false;
            resources.ApplyResources(this.GrdMainGroup, "GrdMainGroup");
            this.GrdMainGroup.Name = "GrdMainGroup";
            this.GrdMainGroup.Rows.Count = 2;
            this.GrdMainGroup.Rows.DefaultSize = 20;
            this.GrdMainGroup.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.GrdMainGroup.StyleInfo = resources.GetString("GrdMainGroup.StyleInfo");
            this.GrdMainGroup.TabStop = false;
            this.GrdMainGroup.Click += new System.EventHandler(this.GrdMainGroup_Click);
            this.GrdMainGroup.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdMainGroup_MouseClick);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            resources.ApplyResources(this.BtnShowAll, "BtnShowAll");
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmMainGroupMaster
            // 
            resources.ApplyResources(this, "$this");
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMainGroupMaster";
            this.Activated += new System.EventHandler(this.FrmMainGroupMaster_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMainGroupMaster_FormClosing);
            this.Load += new System.EventHandler(this.FrmMainGroupMaster_Load);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMainGroup)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblMainGrpCode;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtMainGroupName;
        private System.Windows.Forms.TextBox TxtMainGroupCode;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblMainGrpName;
        private System.Windows.Forms.TextBox TxtSMainGroupCode;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSMainGroupCode;
        private System.Windows.Forms.TextBox TxtSMainGroupName;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnGo;
        private System.Windows.Forms.TextBox TxtPageNo;
        private System.Windows.Forms.Label lblPageDesc;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdMainGroup;
        private System.Windows.Forms.Label Page;
        private System.Windows.Forms.CheckBox chkBankSt;
        private System.Windows.Forms.ComboBox CmbPageSize;
        private System.Windows.Forms.Button button2;
    }
}

