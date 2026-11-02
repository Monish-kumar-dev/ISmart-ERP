namespace SWOT_MFG
{
    partial class FrmRMMapping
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmRMMapping));
            this.GrdRmMap = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TblCtrlRMMap = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.txtSBLItemCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.GrdERMMap = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.textBox1 = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRmMap)).BeginInit();
            this.TblCtrlRMMap.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdERMMap)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdRmMap
            // 
            this.GrdRmMap.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdRmMap.ColumnInfo = "10,1,0,0,0,95,Columns:";
            this.GrdRmMap.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdRmMap.Location = new System.Drawing.Point(10, 19);
            this.GrdRmMap.Name = "GrdRmMap";
            this.GrdRmMap.Rows.DefaultSize = 19;
            this.GrdRmMap.Size = new System.Drawing.Size(1086, 363);
            this.GrdRmMap.StyleInfo = resources.GetString("GrdRmMap.StyleInfo");
            this.GrdRmMap.TabIndex = 0;
            this.GrdRmMap.AfterEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.GrdRmMap_AfterEdit);
            this.GrdRmMap.SetupEditor += new C1.Win.C1FlexGrid.RowColEventHandler(this.GrdRmMap_SetupEditor);
            this.GrdRmMap.DoubleClick += new System.EventHandler(this.GrdRmMap_DoubleClick);
            this.GrdRmMap.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdRmMap_KeyDown);
            this.GrdRmMap.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdRmMap_KeyPress);
            // 
            // TblCtrlRMMap
            // 
            this.TblCtrlRMMap.Controls.Add(this.Add);
            this.TblCtrlRMMap.Controls.Add(this.Edit);
            this.TblCtrlRMMap.Location = new System.Drawing.Point(1, 2);
            this.TblCtrlRMMap.Name = "TblCtrlRMMap";
            this.TblCtrlRMMap.SelectedIndex = 0;
            this.TblCtrlRMMap.Size = new System.Drawing.Size(1110, 476);
            this.TblCtrlRMMap.TabIndex = 7;
            this.TblCtrlRMMap.SelectedIndexChanged += new System.EventHandler(this.TblCtrlRMMap_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(255)))));
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.GrdRmMap);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1102, 450);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(555, 399);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 11;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(477, 399);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 10;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.txtSBLItemCode);
            this.Edit.Controls.Add(this.label1);
            this.Edit.Controls.Add(this.GrdERMMap);
            this.Edit.Controls.Add(this.textBox1);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1102, 450);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(588, 13);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 279;
            this.BtnShowAll.Text = "&ShowAll";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // txtSBLItemCode
            // 
            this.txtSBLItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSBLItemCode.Location = new System.Drawing.Point(366, 23);
            this.txtSBLItemCode.Name = "txtSBLItemCode";
            this.txtSBLItemCode.Size = new System.Drawing.Size(150, 20);
            this.txtSBLItemCode.TabIndex = 278;
            this.txtSBLItemCode.TextChanged += new System.EventHandler(this.txtSBLItemCode_TextChanged);
            this.txtSBLItemCode.DoubleClick += new System.EventHandler(this.txtSBLItemCode_DoubleClick);
            this.txtSBLItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtSBLItemCode_KeyDown);
            this.txtSBLItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtSBLItemCode_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(287, 28);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(74, 13);
            this.label1.TabIndex = 277;
            this.label1.Text = "BL ItemCode :";
            // 
            // GrdERMMap
            // 
            this.GrdERMMap.ColumnInfo = resources.GetString("GrdERMMap.ColumnInfo");
            this.GrdERMMap.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdERMMap.Location = new System.Drawing.Point(95, 54);
            this.GrdERMMap.Name = "GrdERMMap";
            this.GrdERMMap.Rows.Count = 2;
            this.GrdERMMap.Rows.DefaultSize = 19;
            this.GrdERMMap.Size = new System.Drawing.Size(913, 359);
            this.GrdERMMap.StyleInfo = resources.GetString("GrdERMMap.StyleInfo");
            this.GrdERMMap.TabIndex = 276;
            this.GrdERMMap.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdERMMap_MouseClick);
            // 
            // textBox1
            // 
            this.textBox1.Location = new System.Drawing.Point(48, 404);
            this.textBox1.MaxLength = 15;
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(27, 20);
            this.textBox1.TabIndex = 275;
            this.textBox1.Visible = false;
            this.textBox1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox1_KeyPress);
            this.textBox1.Validated += new System.EventHandler(this.textBox1_Validated);
            // 
            // FrmRMMapping
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1115, 480);
            this.Controls.Add(this.TblCtrlRMMap);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmRMMapping";
            this.Text = "RM Mapping";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmRMMapping_FormClosing);
            this.Load += new System.EventHandler(this.FrmRMMapping_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdRmMap)).EndInit();
            this.TblCtrlRMMap.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdERMMap)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GrdRmMap;
        private System.Windows.Forms.TabControl TblCtrlRMMap;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox textBox1;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdERMMap;
        private System.Windows.Forms.TextBox txtSBLItemCode;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button BtnShowAll;
    }
}