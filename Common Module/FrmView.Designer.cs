namespace SWOT_MFG
{
    partial class FrmView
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmView));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblSearch = new System.Windows.Forms.Label();
            this.TxtSearch = new System.Windows.Forms.TextBox();
            this.LblLableSearch = new System.Windows.Forms.Label();
            this.LblNoRecordFound = new System.Windows.Forms.Label();
            this.GrdSearch = new SWOT_MFG.DataGridViewEx();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSearch)).BeginInit();
            this.SuspendLayout();
            // 
            // LblSearch
            // 
            resources.ApplyResources(this.LblSearch, "LblSearch");
            this.LblSearch.ForeColor = System.Drawing.Color.Navy;
            this.LblSearch.Name = "LblSearch";
            // 
            // TxtSearch
            // 
            this.TxtSearch.AcceptsReturn = true;
            this.TxtSearch.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.TxtSearch, "TxtSearch");
            this.TxtSearch.Name = "TxtSearch";
            this.TxtSearch.Tag = "";
            this.TxtSearch.TextChanged += new System.EventHandler(this.TxtSearch_TextChanged);
            this.TxtSearch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSearch_KeyDown);
            this.TxtSearch.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSearch_KeyPress);
            // 
            // LblLableSearch
            // 
            resources.ApplyResources(this.LblLableSearch, "LblLableSearch");
            this.LblLableSearch.ForeColor = System.Drawing.Color.Navy;
            this.LblLableSearch.Name = "LblLableSearch";
            // 
            // LblNoRecordFound
            // 
            resources.ApplyResources(this.LblNoRecordFound, "LblNoRecordFound");
            this.LblNoRecordFound.ForeColor = System.Drawing.Color.Navy;
            this.LblNoRecordFound.Name = "LblNoRecordFound";
            // 
            // GrdSearch
            // 
            this.GrdSearch.AllowUserToAddRows = false;
            this.GrdSearch.AllowUserToDeleteRows = false;
            this.GrdSearch.AllowUserToResizeRows = false;
            this.GrdSearch.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill;
            this.GrdSearch.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F);
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSearch.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            resources.ApplyResources(this.GrdSearch, "GrdSearch");
            this.GrdSearch.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSearch.GridColor = System.Drawing.Color.Black;
            this.GrdSearch.Name = "GrdSearch";
            this.GrdSearch.ReadOnly = true;
            this.GrdSearch.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSearch.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSearch.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSearch_CellContentClick);
            this.GrdSearch.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSearch_CellDoubleClick);
            this.GrdSearch.ColumnHeaderMouseClick += new System.Windows.Forms.DataGridViewCellMouseEventHandler(this.GrdSearch_ColumnHeaderMouseClick);
            this.GrdSearch.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSearch_RowsAdded);
            this.GrdSearch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdSearch_KeyDown);
            this.GrdSearch.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdSearch_KeyPress);
            // 
            // FrmView
            // 
            resources.ApplyResources(this, "$this");
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Controls.Add(this.LblNoRecordFound);
            this.Controls.Add(this.GrdSearch);
            this.Controls.Add(this.LblLableSearch);
            this.Controls.Add(this.TxtSearch);
            this.Controls.Add(this.LblSearch);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmView";
            this.Activated += new System.EventHandler(this.FrmView_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmView_FormClosing);
            this.Load += new System.EventHandler(this.FrmView_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmView_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdSearch)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label LblSearch;
        private System.Windows.Forms.TextBox TxtSearch;
        private System.Windows.Forms.Label LblLableSearch;
        private DataGridViewEx GrdSearch;
        private System.Windows.Forms.Label LblNoRecordFound;
    }
}