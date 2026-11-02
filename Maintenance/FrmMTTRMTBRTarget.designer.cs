namespace SWOT_MFG
{
    partial class FrmProductionTarget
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProductionTarget));
            this.label1 = new System.Windows.Forms.Label();
            this.txtAccyear = new System.Windows.Forms.TextBox();
            this.FlxMTTR = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.tbadd = new System.Windows.Forms.TabPage();
            this.tbedit = new System.Windows.Forms.TabPage();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.label21 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.txtsacc = new System.Windows.Forms.TextBox();
            this.GrdMTTR = new C1.Win.C1FlexGrid.C1FlexGrid();
            ((System.ComponentModel.ISupportInitialize)(this.FlxMTTR)).BeginInit();
            this.tabControl1.SuspendLayout();
            this.tbadd.SuspendLayout();
            this.tbedit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMTTR)).BeginInit();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(254, 28);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(122, 15);
            this.label1.TabIndex = 0;
            this.label1.Text = "Accounting Year :\t ";
            // 
            // txtAccyear
            // 
            this.txtAccyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtAccyear.Enabled = false;
            this.txtAccyear.Location = new System.Drawing.Point(382, 27);
            this.txtAccyear.Name = "txtAccyear";
            this.txtAccyear.Size = new System.Drawing.Size(137, 20);
            this.txtAccyear.TabIndex = 1;
            // 
            // FlxMTTR
            // 
            this.FlxMTTR.ColumnInfo = resources.GetString("FlxMTTR.ColumnInfo");
            this.FlxMTTR.Location = new System.Drawing.Point(23, 69);
            this.FlxMTTR.Name = "FlxMTTR";
            this.FlxMTTR.Rows.Count = 13;
            this.FlxMTTR.Rows.DefaultSize = 19;
            this.FlxMTTR.Size = new System.Drawing.Size(726, 251);
            this.FlxMTTR.TabIndex = 2;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(388, 339);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 174;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(285, 339);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 173;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.tbadd);
            this.tabControl1.Controls.Add(this.tbedit);
            this.tabControl1.Location = new System.Drawing.Point(4, 4);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(781, 411);
            this.tabControl1.TabIndex = 175;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // tbadd
            // 
            this.tbadd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.tbadd.Controls.Add(this.FlxMTTR);
            this.tbadd.Controls.Add(this.label1);
            this.tbadd.Controls.Add(this.txtAccyear);
            this.tbadd.Controls.Add(this.BtnCancel);
            this.tbadd.Controls.Add(this.BtnSubmit);
            this.tbadd.Location = new System.Drawing.Point(4, 22);
            this.tbadd.Name = "tbadd";
            this.tbadd.Padding = new System.Windows.Forms.Padding(3);
            this.tbadd.Size = new System.Drawing.Size(773, 385);
            this.tbadd.TabIndex = 0;
            this.tbadd.Text = "Add";
            // 
            // tbedit
            // 
            this.tbedit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.tbedit.Controls.Add(this.BtnShowAll);
            this.tbedit.Controls.Add(this.label21);
            this.tbedit.Controls.Add(this.label2);
            this.tbedit.Controls.Add(this.txtsacc);
            this.tbedit.Controls.Add(this.GrdMTTR);
            this.tbedit.Location = new System.Drawing.Point(4, 22);
            this.tbedit.Name = "tbedit";
            this.tbedit.Padding = new System.Windows.Forms.Padding(3);
            this.tbedit.Size = new System.Drawing.Size(773, 385);
            this.tbedit.TabIndex = 1;
            this.tbedit.Text = "Edit";
            this.tbedit.Click += new System.EventHandler(this.tbedit_Click);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(580, 17);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 7, 4, 7);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 444;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // label21
            // 
            this.label21.AutoSize = true;
            this.label21.ForeColor = System.Drawing.Color.Blue;
            this.label21.Location = new System.Drawing.Point(488, 27);
            this.label21.Name = "label21";
            this.label21.Size = new System.Drawing.Size(48, 13);
            this.label21.TabIndex = 387;
            this.label21.Text = "Press F1";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(214, 24);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(122, 15);
            this.label2.TabIndex = 384;
            this.label2.Text = "Accounting Year :\t ";
            // 
            // txtsacc
            // 
            this.txtsacc.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtsacc.Location = new System.Drawing.Point(342, 23);
            this.txtsacc.Name = "txtsacc";
            this.txtsacc.Size = new System.Drawing.Size(137, 20);
            this.txtsacc.TabIndex = 385;
            this.txtsacc.TextChanged += new System.EventHandler(this.txtsacc_TextChanged);
            this.txtsacc.DoubleClick += new System.EventHandler(this.txtsacc_DoubleClick);
            this.txtsacc.Enter += new System.EventHandler(this.txtsacc_Enter);
            this.txtsacc.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtsacc_KeyDown);
            this.txtsacc.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtsacc_KeyPress);
            this.txtsacc.Leave += new System.EventHandler(this.txtsacc_Leave);
            // 
            // GrdMTTR
            // 
            this.GrdMTTR.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdMTTR.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdMTTR.ColumnInfo = resources.GetString("GrdMTTR.ColumnInfo");
            this.GrdMTTR.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdMTTR.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdMTTR.Location = new System.Drawing.Point(190, 63);
            this.GrdMTTR.Name = "GrdMTTR";
            this.GrdMTTR.Rows.Count = 2;
            this.GrdMTTR.Rows.DefaultSize = 20;
            this.GrdMTTR.ShowCursor = true;
            this.GrdMTTR.Size = new System.Drawing.Size(394, 304);
            this.GrdMTTR.StyleInfo = resources.GetString("GrdMTTR.StyleInfo");
            this.GrdMTTR.TabIndex = 383;
            this.GrdMTTR.TabStop = false;
            this.GrdMTTR.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdMTTR_MouseClick);
            // 
            // FrmProductionTarget
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(790, 421);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProductionTarget";
            this.Tag = "MTTR/MTBR Target";
            this.Text = "MTTR/MTBR Target";
            this.Load += new System.EventHandler(this.FrmMTTRMTBRTarget_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlxMTTR)).EndInit();
            this.tabControl1.ResumeLayout(false);
            this.tbadd.ResumeLayout(false);
            this.tbadd.PerformLayout();
            this.tbedit.ResumeLayout(false);
            this.tbedit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMTTR)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox txtAccyear;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxMTTR;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage tbadd;
        private System.Windows.Forms.TabPage tbedit;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdMTTR;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox txtsacc;
        private System.Windows.Forms.Label label21;
        private System.Windows.Forms.Button BtnShowAll;
    }
}