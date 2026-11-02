namespace SWOT_MFG
{
    partial class PopUp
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(PopUp));
            this.FlxPopup = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtSearch = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnMissingQty = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.TxtEmpcode = new System.Windows.Forms.TextBox();
            this.LblEmployee = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.FlxPopup)).BeginInit();
            this.SuspendLayout();
            // 
            // FlxPopup
            // 
            this.FlxPopup.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlxPopup.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxPopup.ColumnInfo = resources.GetString("FlxPopup.ColumnInfo");
            this.FlxPopup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxPopup.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxPopup.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlxPopup.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxPopup.Location = new System.Drawing.Point(1, 31);
            this.FlxPopup.MinimumSize = new System.Drawing.Size(400, 50);
            this.FlxPopup.Name = "FlxPopup";
            this.FlxPopup.Rows.Count = 2;
            this.FlxPopup.Rows.DefaultSize = 20;
            this.FlxPopup.ShowCursor = true;
            this.FlxPopup.Size = new System.Drawing.Size(744, 371);
            this.FlxPopup.StyleInfo = resources.GetString("FlxPopup.StyleInfo");
            this.FlxPopup.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxPopup.TabIndex = 2;
            this.FlxPopup.Tag = "SSSSSOOO";
            this.FlxPopup.CellChecked += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxPopup_CellChecked);
            this.FlxPopup.DoubleClick += new System.EventHandler(this.FlxPopup_DoubleClick);
            this.FlxPopup.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxPopup_KeyDown);
            this.FlxPopup.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxPopup_KeyPress);
            // 
            // TxtSearch
            // 
            this.TxtSearch.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSearch.Location = new System.Drawing.Point(76, 7);
            this.TxtSearch.Name = "TxtSearch";
            this.TxtSearch.Size = new System.Drawing.Size(276, 20);
            this.TxtSearch.TabIndex = 375;
            this.TxtSearch.Visible = false;
            this.TxtSearch.TextChanged += new System.EventHandler(this.TxtSearch_TextChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(12, 9);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(52, 15);
            this.label1.TabIndex = 374;
            this.label1.Text = "Search :";
            this.label1.Visible = false;
            // 
            // BtnMissingQty
            // 
            this.BtnMissingQty.BackColor = System.Drawing.Color.White;
            this.BtnMissingQty.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnMissingQty.BackgroundImage")));
            this.BtnMissingQty.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnMissingQty.Cursor = System.Windows.Forms.Cursors.Default;
            this.BtnMissingQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnMissingQty.ForeColor = System.Drawing.Color.White;
            this.BtnMissingQty.Location = new System.Drawing.Point(342, 404);
            this.BtnMissingQty.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnMissingQty.Name = "BtnMissingQty";
            this.BtnMissingQty.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.BtnMissingQty.Size = new System.Drawing.Size(77, 30);
            this.BtnMissingQty.TabIndex = 371;
            this.BtnMissingQty.Text = "&Ok";
            this.BtnMissingQty.UseVisualStyleBackColor = false;
            this.BtnMissingQty.Click += new System.EventHandler(this.BtnMissingQty_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.Image = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.Image")));
            this.BtnRefresh.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnRefresh.Location = new System.Drawing.Point(359, 5);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(67, 24);
            this.BtnRefresh.TabIndex = 6796;
            this.BtnRefresh.Text = "Refresh";
            this.BtnRefresh.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Visible = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // TxtEmpcode
            // 
            this.TxtEmpcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpcode.Location = new System.Drawing.Point(528, 7);
            this.TxtEmpcode.Name = "TxtEmpcode";
            this.TxtEmpcode.Size = new System.Drawing.Size(160, 20);
            this.TxtEmpcode.TabIndex = 6797;
            this.TxtEmpcode.Visible = false;
            this.TxtEmpcode.Leave += new System.EventHandler(this.TxtEmpcode_Leave);
            // 
            // LblEmployee
            // 
            this.LblEmployee.AutoSize = true;
            this.LblEmployee.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployee.Location = new System.Drawing.Point(454, 9);
            this.LblEmployee.Name = "LblEmployee";
            this.LblEmployee.Size = new System.Drawing.Size(68, 15);
            this.LblEmployee.TabIndex = 6798;
            this.LblEmployee.Text = "Employee :";
            this.LblEmployee.Visible = false;
            // 
            // PopUp
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.White;
            this.ClientSize = new System.Drawing.Size(746, 439);
            this.Controls.Add(this.LblEmployee);
            this.Controls.Add(this.TxtEmpcode);
            this.Controls.Add(this.BtnRefresh);
            this.Controls.Add(this.TxtSearch);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.BtnMissingQty);
            this.Controls.Add(this.FlxPopup);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "PopUp";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.PopUp_FormClosing);
            this.Load += new System.EventHandler(this.PopUp_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlxPopup)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid FlxPopup;
        public System.Windows.Forms.Button BtnMissingQty;
        private System.Windows.Forms.TextBox TxtSearch;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.TextBox TxtEmpcode;
        private System.Windows.Forms.Label LblEmployee;
    }
}