namespace SWOT_MFG
{
    partial class FrmInvoicePopUp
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmInvoicePopUp));
            this.FlxInvoice = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.PnlDespatchCheckList = new System.Windows.Forms.Panel();
            this.panel3 = new System.Windows.Forms.Panel();
            this.FlxDespatch = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.panel2 = new System.Windows.Forms.Panel();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.panel1 = new System.Windows.Forms.Panel();
            this.label1 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.FlxInvoice)).BeginInit();
            this.PnlDespatchCheckList.SuspendLayout();
            this.panel3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxDespatch)).BeginInit();
            this.panel2.SuspendLayout();
            this.panel1.SuspendLayout();
            this.SuspendLayout();
            // 
            // FlxInvoice
            // 
            this.FlxInvoice.BackColor = System.Drawing.Color.White;
            this.FlxInvoice.BackColorAlternate = System.Drawing.Color.OldLace;
            this.FlxInvoice.BackColorFixed = System.Drawing.Color.DarkKhaki;
            this.FlxInvoice.BackColorSel = System.Drawing.Color.Plum;
            this.FlxInvoice.ColumnInfo = "10,1,0,0,0,95,Columns:";
            this.FlxInvoice.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxInvoice.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxInvoice.ForeColor = System.Drawing.Color.DarkSlateGray;
            this.FlxInvoice.ForeColorFixed = System.Drawing.Color.Black;
            this.FlxInvoice.ForeColorSel = System.Drawing.Color.Black;
            this.FlxInvoice.GridColor = System.Drawing.Color.DarkGray;
            this.FlxInvoice.GridColorFixed = System.Drawing.Color.Black;
            this.FlxInvoice.Location = new System.Drawing.Point(0, 0);
            this.FlxInvoice.Name = "FlxInvoice";
            this.FlxInvoice.NodeClosedPicture = null;
            this.FlxInvoice.NodeOpenPicture = null;
            this.FlxInvoice.OutlineCol = -1;
            this.FlxInvoice.Size = new System.Drawing.Size(851, 517);
            this.FlxInvoice.StyleInfo = resources.GetString("FlxInvoice.StyleInfo");
            this.FlxInvoice.TabIndex = 0;
            this.FlxInvoice.TreeColor = System.Drawing.Color.DarkGray;
            this.FlxInvoice.Click += new System.EventHandler(this.FlxInvoice_Click);
            this.FlxInvoice.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxInvoice_KeyDown);
            // 
            // PnlDespatchCheckList
            // 
            this.PnlDespatchCheckList.Controls.Add(this.panel3);
            this.PnlDespatchCheckList.Controls.Add(this.panel2);
            this.PnlDespatchCheckList.Controls.Add(this.panel1);
            this.PnlDespatchCheckList.Dock = System.Windows.Forms.DockStyle.Fill;
            this.PnlDespatchCheckList.Location = new System.Drawing.Point(0, 0);
            this.PnlDespatchCheckList.Name = "PnlDespatchCheckList";
            this.PnlDespatchCheckList.Size = new System.Drawing.Size(851, 517);
            this.PnlDespatchCheckList.TabIndex = 1;
            // 
            // panel3
            // 
            this.panel3.Controls.Add(this.FlxDespatch);
            this.panel3.Dock = System.Windows.Forms.DockStyle.Fill;
            this.panel3.Location = new System.Drawing.Point(0, 77);
            this.panel3.Name = "panel3";
            this.panel3.Size = new System.Drawing.Size(851, 373);
            this.panel3.TabIndex = 2;
            // 
            // FlxDespatch
            // 
            this.FlxDespatch.BackColor = System.Drawing.Color.White;
            this.FlxDespatch.BackColorAlternate = System.Drawing.Color.OldLace;
            this.FlxDespatch.BackColorFixed = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(128)))), ((int)(((byte)(128)))));
            this.FlxDespatch.BackColorSel = System.Drawing.Color.FromArgb(((int)(((byte)(128)))), ((int)(((byte)(128)))), ((int)(((byte)(255)))));
            this.FlxDespatch.ColumnInfo = "10,1,0,0,0,95,Columns:";
            this.FlxDespatch.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxDespatch.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxDespatch.ForeColor = System.Drawing.Color.DarkSlateGray;
            this.FlxDespatch.ForeColorFixed = System.Drawing.Color.Black;
            this.FlxDespatch.ForeColorSel = System.Drawing.Color.Black;
            this.FlxDespatch.GridColor = System.Drawing.Color.DarkGray;
            this.FlxDespatch.GridColorFixed = System.Drawing.Color.Black;
            this.FlxDespatch.Location = new System.Drawing.Point(0, 0);
            this.FlxDespatch.Name = "FlxDespatch";
            this.FlxDespatch.NodeClosedPicture = null;
            this.FlxDespatch.NodeOpenPicture = null;
            this.FlxDespatch.OutlineCol = -1;
            this.FlxDespatch.Size = new System.Drawing.Size(851, 373);
            this.FlxDespatch.StyleInfo = resources.GetString("FlxDespatch.StyleInfo");
            this.FlxDespatch.TabIndex = 1;
            this.FlxDespatch.TreeColor = System.Drawing.Color.DarkGray;
            this.FlxDespatch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxDespatch_KeyDown);
            // 
            // panel2
            // 
            this.panel2.Controls.Add(this.BtnSubmit);
            this.panel2.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.panel2.Location = new System.Drawing.Point(0, 450);
            this.panel2.Name = "panel2";
            this.panel2.Size = new System.Drawing.Size(851, 67);
            this.panel2.TabIndex = 1;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom)));
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(356, 19);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(139, 34);
            this.BtnSubmit.TabIndex = 45;
            this.BtnSubmit.Text = "&Generate Invoice";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // panel1
            // 
            this.panel1.Controls.Add(this.label1);
            this.panel1.Dock = System.Windows.Forms.DockStyle.Top;
            this.panel1.Location = new System.Drawing.Point(0, 0);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(851, 77);
            this.panel1.TabIndex = 0;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Times New Roman", 15.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Green;
            this.label1.Location = new System.Drawing.Point(328, 31);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(194, 24);
            this.label1.TabIndex = 0;
            this.label1.Text = "Despatch Check List";
            // 
            // FrmInvoicePopUp
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(851, 517);
            this.Controls.Add(this.FlxInvoice);
            this.Controls.Add(this.PnlDespatchCheckList);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmInvoicePopUp";
            this.Tag = "Invoice Pending Details";
            this.Text = "Invoice Pending Details";
            this.Load += new System.EventHandler(this.FrmInvoicePopUp_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlxInvoice)).EndInit();
            this.PnlDespatchCheckList.ResumeLayout(false);
            this.panel3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxDespatch)).EndInit();
            this.panel2.ResumeLayout(false);
            this.panel1.ResumeLayout(false);
            this.panel1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxInvoice;
        private System.Windows.Forms.Panel PnlDespatchCheckList;
        private System.Windows.Forms.Panel panel3;
        private System.Windows.Forms.Panel panel2;
        private System.Windows.Forms.Panel panel1;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxDespatch;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button BtnSubmit;
    }
}