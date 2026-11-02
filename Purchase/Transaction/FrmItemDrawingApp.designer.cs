namespace SWOT_MFG
{
    partial class FrmItemDrawingApp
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmItemDrawingApp));
            this.ChkAppInd = new System.Windows.Forms.CheckBox();
            this.LblMand = new System.Windows.Forms.Label();
            this.GrpBox2 = new System.Windows.Forms.GroupBox();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtItemDrawing = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.GridPurIndApp = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.ChkSlAccQty = new System.Windows.Forms.CheckBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.GrpBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridPurIndApp)).BeginInit();
            this.SuspendLayout();
            // 
            // ChkAppInd
            // 
            this.ChkAppInd.AutoSize = true;
            this.ChkAppInd.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkAppInd.Location = new System.Drawing.Point(857, 23);
            this.ChkAppInd.Name = "ChkAppInd";
            this.ChkAppInd.Size = new System.Drawing.Size(130, 17);
            this.ChkAppInd.TabIndex = 2;
            this.ChkAppInd.Text = "Approved Drawing";
            this.ChkAppInd.UseVisualStyleBackColor = true;
            this.ChkAppInd.CheckedChanged += new System.EventHandler(this.ChkAppInd_CheckedChanged);
            // 
            // LblMand
            // 
            this.LblMand.AutoSize = true;
            this.LblMand.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMand.ForeColor = System.Drawing.Color.Blue;
            this.LblMand.Location = new System.Drawing.Point(844, 291);
            this.LblMand.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblMand.Name = "LblMand";
            this.LblMand.Size = new System.Drawing.Size(121, 16);
            this.LblMand.TabIndex = 46;
            this.LblMand.Text = " Mandatory Fields";
            this.LblMand.Visible = false;
            // 
            // GrpBox2
            // 
            this.GrpBox2.Controls.Add(this.BtnRefresh);
            this.GrpBox2.Controls.Add(this.label1);
            this.GrpBox2.Controls.Add(this.TxtItemDrawing);
            this.GrpBox2.Controls.Add(this.label2);
            this.GrpBox2.Controls.Add(this.GridPurIndApp);
            this.GrpBox2.Controls.Add(this.BtnSubmit);
            this.GrpBox2.Controls.Add(this.ChkSlAccQty);
            this.GrpBox2.Controls.Add(this.BtnCancel);
            this.GrpBox2.Controls.Add(this.ChkAppInd);
            this.GrpBox2.Controls.Add(this.textBox1);
            this.GrpBox2.Location = new System.Drawing.Point(4, 1);
            this.GrpBox2.Name = "GrpBox2";
            this.GrpBox2.Size = new System.Drawing.Size(1215, 484);
            this.GrpBox2.TabIndex = 0;
            this.GrpBox2.TabStop = false;
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.White;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(1040, 16);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 649;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(444, 22);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(55, 15);
            this.label1.TabIndex = 648;
            this.label1.Text = "Press F1";
            // 
            // TxtItemDrawing
            // 
            this.TxtItemDrawing.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemDrawing.Location = new System.Drawing.Point(234, 18);
            this.TxtItemDrawing.Name = "TxtItemDrawing";
            this.TxtItemDrawing.ReadOnly = true;
            this.TxtItemDrawing.Size = new System.Drawing.Size(205, 21);
            this.TxtItemDrawing.TabIndex = 647;
            this.TxtItemDrawing.TextChanged += new System.EventHandler(this.TxtIndentNo_TextChanged);
            this.TxtItemDrawing.DoubleClick += new System.EventHandler(this.TxtIndentNo_DoubleClick);
            this.TxtItemDrawing.Enter += new System.EventHandler(this.TxtIndentNo_Enter);
            this.TxtItemDrawing.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtIndentNo_KeyDown);
            this.TxtItemDrawing.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtIndentNo_KeyPress);
            this.TxtItemDrawing.Leave += new System.EventHandler(this.TxtIndentNo_Leave);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(163, 20);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(59, 15);
            this.label2.TabIndex = 646;
            this.label2.Text = "Entry No :";
            // 
            // GridPurIndApp
            // 
            this.GridPurIndApp.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GridPurIndApp.ColumnInfo = resources.GetString("GridPurIndApp.ColumnInfo");
            this.GridPurIndApp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridPurIndApp.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridPurIndApp.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridPurIndApp.Location = new System.Drawing.Point(8, 54);
            this.GridPurIndApp.Name = "GridPurIndApp";
            this.GridPurIndApp.Rows.Count = 2;
            this.GridPurIndApp.Rows.DefaultSize = 20;
            this.GridPurIndApp.Size = new System.Drawing.Size(1201, 390);
            this.GridPurIndApp.StyleInfo = resources.GetString("GridPurIndApp.StyleInfo");
            this.GridPurIndApp.TabIndex = 3;
            this.GridPurIndApp.Tag = "";
            this.GridPurIndApp.SetupEditor += new C1.Win.C1FlexGrid.RowColEventHandler(this.GridPurIndApp_SetupEditor);
            this.GridPurIndApp.Click += new System.EventHandler(this.GridPurIndApp_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(531, 450);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 4;
            this.BtnSubmit.Text = "&Approval";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Visible = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // ChkSlAccQty
            // 
            this.ChkSlAccQty.AutoSize = true;
            this.ChkSlAccQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkSlAccQty.ForeColor = System.Drawing.Color.Black;
            this.ChkSlAccQty.Location = new System.Drawing.Point(738, 23);
            this.ChkSlAccQty.Name = "ChkSlAccQty";
            this.ChkSlAccQty.Size = new System.Drawing.Size(80, 17);
            this.ChkSlAccQty.TabIndex = 1;
            this.ChkSlAccQty.Text = "Select All";
            this.ChkSlAccQty.UseVisualStyleBackColor = true;
            this.ChkSlAccQty.CheckedChanged += new System.EventHandler(this.ChkSlAccQty_CheckedChanged);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(609, 450);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 5;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Visible = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // textBox1
            // 
            this.textBox1.Location = new System.Drawing.Point(943, 215);
            this.textBox1.MaxLength = 250;
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(100, 21);
            this.textBox1.TabIndex = 645;
            this.textBox1.TabStop = false;
            // 
            // FrmItemDrawingApp
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1223, 488);
            this.Controls.Add(this.GrpBox2);
            this.Controls.Add(this.LblMand);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmItemDrawingApp";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Tag = "Item Drawing Approval";
            this.Text = "Item Drawing Approval";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmPurIndApp_FormClosing);
            this.Load += new System.EventHandler(this.FrmPurIndApp_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmPurIndApp_KeyPress);
            this.GrpBox2.ResumeLayout(false);
            this.GrpBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridPurIndApp)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.CheckBox ChkAppInd;
        private System.Windows.Forms.Label LblMand;
        private System.Windows.Forms.GroupBox GrpBox2;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.CheckBox ChkSlAccQty;
        private C1.Win.C1FlexGrid.C1FlexGrid GridPurIndApp;
        private System.Windows.Forms.TextBox textBox1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtItemDrawing;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button BtnRefresh;
    }
}