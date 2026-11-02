namespace SWOT_MFG
{
    partial class FrmOperationWiseItemDetails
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOperationWiseItemDetails));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.lbl3 = new System.Windows.Forms.Label();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnAction = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.TxtOpName = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtopCode = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.Flxpopup = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Flxpopup)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Controls.Add(this.lbl3);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnAction);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.TxtOpName);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtopCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(990, 57);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // lbl3
            // 
            this.lbl3.AutoSize = true;
            this.lbl3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lbl3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbl3.ForeColor = System.Drawing.Color.Blue;
            this.lbl3.Location = new System.Drawing.Point(323, 26);
            this.lbl3.Name = "lbl3";
            this.lbl3.Size = new System.Drawing.Size(55, 15);
            this.lbl3.TabIndex = 6839;
            this.lbl3.Text = "Press F1";
            this.lbl3.Visible = false;
            // 
            // BtnExport
            // 
            this.BtnExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExport.Image")));
            this.BtnExport.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnExport.Location = new System.Drawing.Point(913, 12);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(67, 35);
            this.BtnExport.TabIndex = 6837;
            this.BtnExport.Text = "Export";
            this.BtnExport.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.button2_Click);
            // 
            // BtnAction
            // 
            this.BtnAction.Image = ((System.Drawing.Image)(resources.GetObject("BtnAction.Image")));
            this.BtnAction.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnAction.Location = new System.Drawing.Point(767, 12);
            this.BtnAction.Name = "BtnAction";
            this.BtnAction.Size = new System.Drawing.Size(67, 35);
            this.BtnAction.TabIndex = 6835;
            this.BtnAction.Text = "Action";
            this.BtnAction.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnAction.UseVisualStyleBackColor = true;
            this.BtnAction.Click += new System.EventHandler(this.BtnAction_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.Image = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.Image")));
            this.BtnRefresh.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnRefresh.Location = new System.Drawing.Point(840, 12);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(67, 35);
            this.BtnRefresh.TabIndex = 6836;
            this.BtnRefresh.Text = "Refresh";
            this.BtnRefresh.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.button3_Click);
            // 
            // TxtOpName
            // 
            this.TxtOpName.Location = new System.Drawing.Point(77, 23);
            this.TxtOpName.Name = "TxtOpName";
            this.TxtOpName.Size = new System.Drawing.Size(242, 20);
            this.TxtOpName.TabIndex = 3;
            this.TxtOpName.DoubleClick += new System.EventHandler(this.TxtOpName_DoubleClick);
            this.TxtOpName.Enter += new System.EventHandler(this.TxtOpName_Enter);
            this.TxtOpName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtOpName_KeyDown);
            this.TxtOpName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtOpName_KeyPress);
            this.TxtOpName.Leave += new System.EventHandler(this.TxtOpName_Leave);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(14, 26);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(59, 13);
            this.label2.TabIndex = 2;
            this.label2.Text = "Operation :";
            // 
            // TxtopCode
            // 
            this.TxtopCode.Location = new System.Drawing.Point(77, 23);
            this.TxtopCode.Name = "TxtopCode";
            this.TxtopCode.Size = new System.Drawing.Size(242, 20);
            this.TxtopCode.TabIndex = 6838;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.Flxpopup);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 57);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(990, 450);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // Flxpopup
            // 
            this.Flxpopup.BackColor = System.Drawing.Color.Gainsboro;
            this.Flxpopup.BackColorAlternate = System.Drawing.Color.LightGray;
            this.Flxpopup.BackColorBkg = System.Drawing.Color.Silver;
            this.Flxpopup.BackColorFixed = System.Drawing.Color.MidnightBlue;
            this.Flxpopup.BackColorSel = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(128)))), ((int)(((byte)(255)))));
            this.Flxpopup.ColumnInfo = "10,1,0,0,0,100,Columns:";
            this.Flxpopup.Dock = System.Windows.Forms.DockStyle.Fill;
            this.Flxpopup.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Flxpopup.ForeColorFixed = System.Drawing.Color.White;
            this.Flxpopup.ForeColorSel = System.Drawing.Color.White;
            this.Flxpopup.GridColor = System.Drawing.Color.Black;
            this.Flxpopup.GridColorFixed = System.Drawing.Color.Black;
            this.Flxpopup.Location = new System.Drawing.Point(3, 16);
            this.Flxpopup.Name = "Flxpopup";
            this.Flxpopup.NodeClosedPicture = null;
            this.Flxpopup.NodeOpenPicture = null;
            this.Flxpopup.OutlineCol = -1;
            this.Flxpopup.Size = new System.Drawing.Size(984, 431);
            this.Flxpopup.StyleInfo = resources.GetString("Flxpopup.StyleInfo");
            this.Flxpopup.TabIndex = 6;
            this.Flxpopup.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(696, 26);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(55, 15);
            this.label1.TabIndex = 6843;
            this.label1.Text = "Press F1";
            this.label1.Visible = false;
            // 
            // TxtItemName
            // 
            this.TxtItemName.Location = new System.Drawing.Point(450, 23);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.Size = new System.Drawing.Size(242, 20);
            this.TxtItemName.TabIndex = 6841;
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(414, 26);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(33, 13);
            this.label3.TabIndex = 6840;
            this.label3.Text = "Item :";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.Location = new System.Drawing.Point(450, 23);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.Size = new System.Drawing.Size(242, 20);
            this.TxtItemCode.TabIndex = 6842;
            // 
            // FrmOperationWiseItemDetails
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(990, 507);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOperationWiseItemDetails";
            this.Tag = "Operation Wise Item Details";
            this.Text = "Operation Wise Item Details";
            this.Load += new System.EventHandler(this.FrmOperationWiseItemDetails_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.Flxpopup)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.TextBox TxtOpName;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnAction;
        private System.Windows.Forms.Button BtnRefresh;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic Flxpopup;
        private System.Windows.Forms.TextBox TxtopCode;
        private System.Windows.Forms.Label lbl3;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtItemCode;
    }
}