namespace SWOT_MFG
{
    partial class FrmDespatchPlanReleaseNote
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmDespatchPlanReleaseNote));
            this.FlxInvoice = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.FlxInvoice)).BeginInit();
            this.SuspendLayout();
            // 
            // FlxInvoice
            // 
            this.FlxInvoice.BackColor = System.Drawing.Color.White;
            this.FlxInvoice.BackColorAlternate = System.Drawing.Color.OldLace;
            this.FlxInvoice.BackColorFixed = System.Drawing.Color.DarkKhaki;
            this.FlxInvoice.BackColorSel = System.Drawing.Color.Plum;
            this.FlxInvoice.Cols = 3;
            this.FlxInvoice.ColumnInfo = "3,1,0,0,0,95,Columns:1{Width:250;Name:\"PlanNo\";Caption:\"Plan No\";}\t2{Width:100;Ca" +
    "ption:\"Select\";AllowMerging:True;Style:\"DataType:System.Boolean;TextAlign:LeftCe" +
    "nter;ImageAlign:CenterCenter;\";}\t";
            this.FlxInvoice.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxInvoice.ForeColor = System.Drawing.Color.DarkSlateGray;
            this.FlxInvoice.ForeColorFixed = System.Drawing.Color.Black;
            this.FlxInvoice.ForeColorSel = System.Drawing.Color.Black;
            this.FlxInvoice.GridColor = System.Drawing.Color.DarkGray;
            this.FlxInvoice.GridColorFixed = System.Drawing.Color.Black;
            this.FlxInvoice.Location = new System.Drawing.Point(8, 8);
            this.FlxInvoice.Name = "FlxInvoice";
            this.FlxInvoice.NodeClosedPicture = null;
            this.FlxInvoice.NodeOpenPicture = null;
            this.FlxInvoice.OutlineCol = -1;
            this.FlxInvoice.Rows = 2;
            this.FlxInvoice.Size = new System.Drawing.Size(570, 236);
            this.FlxInvoice.StyleInfo = resources.GetString("FlxInvoice.StyleInfo");
            this.FlxInvoice.TabIndex = 1;
            this.FlxInvoice.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(201, 248);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 9;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(281, 248);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 10;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // FrmDespatchPlanReleaseNote
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(590, 281);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.FlxInvoice);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmDespatchPlanReleaseNote";
            this.Text = "Despatch Plan Release Note";
            this.Load += new System.EventHandler(this.FrmDespatchPlanReleaseNote_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlxInvoice)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxInvoice;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
    }
}