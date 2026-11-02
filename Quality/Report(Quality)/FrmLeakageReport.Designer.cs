namespace SWOT_MFG
{
    partial class FrmLeakageReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLeakageReport));
            this.FlxLeakage = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            ((System.ComponentModel.ISupportInitialize)(this.FlxLeakage)).BeginInit();
            this.SuspendLayout();
            // 
            // FlxLeakage
            // 
            this.FlxLeakage.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.FlxLeakage.Cols = 0;
            this.FlxLeakage.ColumnInfo = "0,0,0,0,0,95,Columns:";
            this.FlxLeakage.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxLeakage.FixedCols = 0;
            this.FlxLeakage.FixedRows = 0;
            this.FlxLeakage.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlxLeakage.Location = new System.Drawing.Point(0, 0);
            this.FlxLeakage.Name = "FlxLeakage";
            this.FlxLeakage.NodeClosedPicture = null;
            this.FlxLeakage.NodeOpenPicture = null;
            this.FlxLeakage.OutlineCol = -1;
            this.FlxLeakage.Rows = 0;
            this.FlxLeakage.Size = new System.Drawing.Size(1196, 693);
            this.FlxLeakage.TabIndex = 0;
            this.FlxLeakage.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmLeakageReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1196, 693);
            this.Controls.Add(this.FlxLeakage);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmLeakageReport";
            this.Text = "Leakage Test Report";
            this.Load += new System.EventHandler(this.FrmLeakageReport_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlxLeakage)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxLeakage;
    }
}