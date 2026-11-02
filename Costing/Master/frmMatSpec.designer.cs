namespace SWOT_MFG
{
    partial class frmMatSpec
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(frmMatSpec));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TblCtrlPrdFamilyMaster = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.lblInsRow = new System.Windows.Forms.Label();
            this.lblhelp1 = new System.Windows.Forms.Label();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.btnSave = new System.Windows.Forms.Button();
            this.BtnCan = new System.Windows.Forms.Button();
            this.GrdMatSpec = new SWOT_MFG.DataGridViewEx();
            this.TxtDescription = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TxtMaterialShape = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TxtMaterialStandard = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TxtMaterialGrade = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Report = new System.Windows.Forms.TabPage();
            this.c1FlexGrid1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Refresh = new System.Windows.Forms.Button();
            this.Process = new System.Windows.Forms.Button();
            this.Export = new System.Windows.Forms.Button();
            this.TblCtrlPrdFamilyMaster.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMatSpec)).BeginInit();
            this.Report.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).BeginInit();
            this.SuspendLayout();
            // 
            // TblCtrlPrdFamilyMaster
            // 
            this.TblCtrlPrdFamilyMaster.Controls.Add(this.Add);
            this.TblCtrlPrdFamilyMaster.Controls.Add(this.Report);
            this.TblCtrlPrdFamilyMaster.Location = new System.Drawing.Point(0, 2);
            this.TblCtrlPrdFamilyMaster.Name = "TblCtrlPrdFamilyMaster";
            this.TblCtrlPrdFamilyMaster.SelectedIndex = 0;
            this.TblCtrlPrdFamilyMaster.Size = new System.Drawing.Size(638, 383);
            this.TblCtrlPrdFamilyMaster.TabIndex = 4;
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.lblInsRow);
            this.Add.Controls.Add(this.lblhelp1);
            this.Add.Controls.Add(this.LblDelRow);
            this.Add.Controls.Add(this.btnSave);
            this.Add.Controls.Add(this.BtnCan);
            this.Add.Controls.Add(this.GrdMatSpec);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(630, 357);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // lblInsRow
            // 
            this.lblInsRow.AutoSize = true;
            this.lblInsRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.lblInsRow.Location = new System.Drawing.Point(35, 13);
            this.lblInsRow.Name = "lblInsRow";
            this.lblInsRow.Size = new System.Drawing.Size(133, 15);
            this.lblInsRow.TabIndex = 738;
            this.lblInsRow.Text = "Press F3 To Insert Row";
            this.lblInsRow.Visible = false;
            // 
            // lblhelp1
            // 
            this.lblhelp1.AutoSize = true;
            this.lblhelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp1.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp1.Location = new System.Drawing.Point(-410, 40);
            this.lblhelp1.Name = "lblhelp1";
            this.lblhelp1.Size = new System.Drawing.Size(105, 15);
            this.lblhelp1.TabIndex = 737;
            this.lblhelp1.Text = "Press F1 For Help";
            this.lblhelp1.Visible = false;
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(248, 13);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(143, 15);
            this.LblDelRow.TabIndex = 736;
            this.LblDelRow.Text = "Press F2 For Delete Row";
            this.LblDelRow.Visible = false;
            // 
            // btnSave
            // 
            this.btnSave.BackColor = System.Drawing.Color.White;
            this.btnSave.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnSave.BackgroundImage")));
            this.btnSave.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnSave.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnSave.ForeColor = System.Drawing.Color.White;
            this.btnSave.Location = new System.Drawing.Point(191, 297);
            this.btnSave.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.btnSave.Name = "btnSave";
            this.btnSave.Size = new System.Drawing.Size(100, 34);
            this.btnSave.TabIndex = 5;
            this.btnSave.Text = "&Submit";
            this.btnSave.UseVisualStyleBackColor = false;
            this.btnSave.Click += new System.EventHandler(this.btnSave_Click);
            // 
            // BtnCan
            // 
            this.BtnCan.BackColor = System.Drawing.Color.White;
            this.BtnCan.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCan.BackgroundImage")));
            this.BtnCan.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCan.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCan.ForeColor = System.Drawing.Color.White;
            this.BtnCan.Location = new System.Drawing.Point(291, 297);
            this.BtnCan.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCan.Name = "BtnCan";
            this.BtnCan.Size = new System.Drawing.Size(100, 34);
            this.BtnCan.TabIndex = 6;
            this.BtnCan.Text = "&Cancel";
            this.BtnCan.UseVisualStyleBackColor = false;
            this.BtnCan.Click += new System.EventHandler(this.BtnCan_Click);
            // 
            // GrdMatSpec
            // 
            this.GrdMatSpec.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdMatSpec.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdMatSpec.ColumnHeadersHeight = 40;
            this.GrdMatSpec.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdMatSpec.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.TxtDescription,
            this.TxtMaterialShape,
            this.TxtMaterialStandard,
            this.TxtMaterialGrade});
            this.GrdMatSpec.GridColor = System.Drawing.Color.Black;
            this.GrdMatSpec.Location = new System.Drawing.Point(9, 31);
            this.GrdMatSpec.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrdMatSpec.Name = "GrdMatSpec";
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle4.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle4.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle4.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle4.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle4.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdMatSpec.RowHeadersDefaultCellStyle = dataGridViewCellStyle4;
            this.GrdMatSpec.RowHeadersWidth = 70;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdMatSpec.RowsDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdMatSpec.Size = new System.Drawing.Size(599, 261);
            this.GrdMatSpec.TabIndex = 3;
            this.GrdMatSpec.Tag = "";
            this.GrdMatSpec.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdMatSpec_RowsAdded);
            this.GrdMatSpec.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdMatSpec_KeyDown);
            // 
            // TxtDescription
            // 
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.TxtDescription.DefaultCellStyle = dataGridViewCellStyle2;
            this.TxtDescription.HeaderText = "Description";
            this.TxtDescription.Name = "TxtDescription";
            this.TxtDescription.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.TxtDescription.Width = 125;
            // 
            // TxtMaterialShape
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.TxtMaterialShape.DefaultCellStyle = dataGridViewCellStyle3;
            this.TxtMaterialShape.HeaderText = "Material Shape";
            this.TxtMaterialShape.Name = "TxtMaterialShape";
            this.TxtMaterialShape.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.TxtMaterialShape.Width = 200;
            // 
            // TxtMaterialStandard
            // 
            this.TxtMaterialStandard.HeaderText = "Material Standard";
            this.TxtMaterialStandard.Name = "TxtMaterialStandard";
            // 
            // TxtMaterialGrade
            // 
            this.TxtMaterialGrade.HeaderText = "Material Grade";
            this.TxtMaterialGrade.Name = "TxtMaterialGrade";
            // 
            // Report
            // 
            this.Report.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Report.Controls.Add(this.c1FlexGrid1);
            this.Report.Controls.Add(this.Refresh);
            this.Report.Controls.Add(this.Process);
            this.Report.Controls.Add(this.Export);
            this.Report.Location = new System.Drawing.Point(4, 22);
            this.Report.Name = "Report";
            this.Report.Size = new System.Drawing.Size(630, 357);
            this.Report.TabIndex = 1;
            this.Report.Text = "Report";
            // 
            // c1FlexGrid1
            // 
            this.c1FlexGrid1.BackColor = System.Drawing.Color.White;
            this.c1FlexGrid1.ColumnInfo = resources.GetString("c1FlexGrid1.ColumnInfo");
            this.c1FlexGrid1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.c1FlexGrid1.ForeColor = System.Drawing.Color.Black;
            this.c1FlexGrid1.Location = new System.Drawing.Point(8, 71);
            this.c1FlexGrid1.Name = "c1FlexGrid1";
            this.c1FlexGrid1.Rows.Count = 1;
            this.c1FlexGrid1.Rows.DefaultSize = 20;
            this.c1FlexGrid1.Size = new System.Drawing.Size(615, 258);
            this.c1FlexGrid1.StyleInfo = resources.GetString("c1FlexGrid1.StyleInfo");
            this.c1FlexGrid1.TabIndex = 49;
            // 
            // Refresh
            // 
            this.Refresh.BackColor = System.Drawing.Color.White;
            this.Refresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Refresh.BackgroundImage")));
            this.Refresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Refresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Refresh.ForeColor = System.Drawing.Color.White;
            this.Refresh.Location = new System.Drawing.Point(373, 18);
            this.Refresh.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Refresh.Name = "Refresh";
            this.Refresh.Size = new System.Drawing.Size(100, 29);
            this.Refresh.TabIndex = 48;
            this.Refresh.Text = "&Refresh";
            this.Refresh.UseVisualStyleBackColor = false;
            this.Refresh.Click += new System.EventHandler(this.Refresh_Click);
            // 
            // Process
            // 
            this.Process.BackColor = System.Drawing.Color.White;
            this.Process.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Process.BackgroundImage")));
            this.Process.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Process.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Process.ForeColor = System.Drawing.Color.White;
            this.Process.Location = new System.Drawing.Point(157, 18);
            this.Process.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Process.Name = "Process";
            this.Process.Size = new System.Drawing.Size(100, 29);
            this.Process.TabIndex = 47;
            this.Process.Text = "&Process";
            this.Process.UseVisualStyleBackColor = false;
            this.Process.Click += new System.EventHandler(this.Process_Click);
            // 
            // Export
            // 
            this.Export.BackColor = System.Drawing.Color.White;
            this.Export.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Export.BackgroundImage")));
            this.Export.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Export.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Export.ForeColor = System.Drawing.Color.White;
            this.Export.Location = new System.Drawing.Point(265, 18);
            this.Export.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Export.Name = "Export";
            this.Export.Size = new System.Drawing.Size(100, 29);
            this.Export.TabIndex = 46;
            this.Export.Text = "&Export";
            this.Export.UseVisualStyleBackColor = false;
            this.Export.Click += new System.EventHandler(this.Export_Click);
            // 
            // frmMatSpec
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(639, 386);
            this.Controls.Add(this.TblCtrlPrdFamilyMaster);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmMatSpec";
            this.Text = "Material Specification";
            this.Load += new System.EventHandler(this.frmMatSpec_Load);
            this.TblCtrlPrdFamilyMaster.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMatSpec)).EndInit();
            this.Report.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TblCtrlPrdFamilyMaster;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Button btnSave;
        private System.Windows.Forms.Button BtnCan;
        private SWOT_MFG.DataGridViewEx GrdMatSpec;
        private System.Windows.Forms.DataGridViewTextBoxColumn TxtDescription;
        private System.Windows.Forms.DataGridViewTextBoxColumn TxtMaterialShape;
        private System.Windows.Forms.DataGridViewTextBoxColumn TxtMaterialStandard;
        private System.Windows.Forms.DataGridViewTextBoxColumn TxtMaterialGrade;
        private System.Windows.Forms.Label lblInsRow;
        private System.Windows.Forms.Label lblhelp1;
        private System.Windows.Forms.Label LblDelRow;
        private System.Windows.Forms.TabPage Report;
        private System.Windows.Forms.Button Refresh;
        private System.Windows.Forms.Button Process;
        private System.Windows.Forms.Button Export;
        private C1.Win.C1FlexGrid.C1FlexGrid c1FlexGrid1;
    }
}