namespace SWOT_MFG
{
    partial class FrmPayrollJvMapping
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPayrollJvMapping));
            this.TbCtrlMacChkMap = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.FlxGrdCustItemMap = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblRowInsert = new System.Windows.Forms.Label();
            this.lblrow = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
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
            this.TbCtrlMacChkMap.Size = new System.Drawing.Size(710, 360);
            this.TbCtrlMacChkMap.TabIndex = 1;
            this.TbCtrlMacChkMap.SelectedIndexChanged += new System.EventHandler(this.TbCtrlMacChkMap_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.GrpAdd);
            this.Add.Location = new System.Drawing.Point(4, 23);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(702, 333);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // GrpAdd
            // 
            this.GrpAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.GrpAdd.Controls.Add(this.FlxGrdCustItemMap);
            this.GrpAdd.Controls.Add(this.LblRowInsert);
            this.GrpAdd.Controls.Add(this.lblrow);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Location = new System.Drawing.Point(4, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(694, 335);
            this.GrpAdd.TabIndex = 1;
            this.GrpAdd.TabStop = false;
            // 
            // FlxGrdCustItemMap
            // 
            this.FlxGrdCustItemMap.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlxGrdCustItemMap.BackColor = System.Drawing.Color.LightGray;
            this.FlxGrdCustItemMap.ColumnInfo = resources.GetString("FlxGrdCustItemMap.ColumnInfo");
            this.FlxGrdCustItemMap.Font = new System.Drawing.Font("Calibri", 9F);
            this.FlxGrdCustItemMap.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdCustItemMap.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdCustItemMap.Location = new System.Drawing.Point(13, 30);
            this.FlxGrdCustItemMap.Name = "FlxGrdCustItemMap";
            this.FlxGrdCustItemMap.Rows.Count = 2;
            this.FlxGrdCustItemMap.Rows.DefaultSize = 21;
            this.FlxGrdCustItemMap.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlxGrdCustItemMap.ShowCursor = true;
            this.FlxGrdCustItemMap.Size = new System.Drawing.Size(675, 262);
            this.FlxGrdCustItemMap.StyleInfo = resources.GetString("FlxGrdCustItemMap.StyleInfo");
            this.FlxGrdCustItemMap.TabIndex = 1;
            this.FlxGrdCustItemMap.Tag = "";
            this.FlxGrdCustItemMap.EnterCell += new System.EventHandler(this.FlxGrdCustItemMap_EnterCell);
            this.FlxGrdCustItemMap.BeforeEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxGrdCustItemMap_BeforeEdit);
            this.FlxGrdCustItemMap.TextChanged += new System.EventHandler(this.FlxGrdCustItemMap_TextChanged);
            this.FlxGrdCustItemMap.DoubleClick += new System.EventHandler(this.FlxGrdCustItemMap_DoubleClick);
            this.FlxGrdCustItemMap.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxGrdCustItemMap_KeyDown);
            this.FlxGrdCustItemMap.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxGrdCustItemMap_KeyPress);
            // 
            // LblRowInsert
            // 
            this.LblRowInsert.AutoSize = true;
            this.LblRowInsert.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowInsert.ForeColor = System.Drawing.Color.Blue;
            this.LblRowInsert.Location = new System.Drawing.Point(139, 13);
            this.LblRowInsert.Name = "LblRowInsert";
            this.LblRowInsert.Size = new System.Drawing.Size(127, 14);
            this.LblRowInsert.TabIndex = 74;
            this.LblRowInsert.Text = "Press F3 To Insert Row";
            this.LblRowInsert.Visible = false;
            // 
            // lblrow
            // 
            this.lblrow.AutoSize = true;
            this.lblrow.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrow.ForeColor = System.Drawing.Color.Blue;
            this.lblrow.Location = new System.Drawing.Point(423, 13);
            this.lblrow.Name = "lblrow";
            this.lblrow.Size = new System.Drawing.Size(132, 14);
            this.lblrow.TabIndex = 75;
            this.lblrow.Text = "Press F2 To Delete Row";
            this.lblrow.Visible = false;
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
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(245, 295);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(349, 295);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 3;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // FrmPayrollJvMapping
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 14F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(714, 365);
            this.Controls.Add(this.TbCtrlMacChkMap);
            this.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPayrollJvMapping";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "PayrollJV Mapping";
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
        private System.Windows.Forms.Label LblRowInsert;
        private System.Windows.Forms.Label lblrow;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdCustItemMap;
    }
}