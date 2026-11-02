namespace SWOT_MFG
{
    partial class FrmItemApproval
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
            this.components = new System.ComponentModel.Container();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmItemApproval));
            this.ChkAppItem = new System.Windows.Forms.CheckBox();
            this.LblMand = new System.Windows.Forms.Label();
            this.GrpBox2 = new System.Windows.Forms.GroupBox();
            this.GridItemApproval = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TxtSubName = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.txtMainName = new System.Windows.Forms.TextBox();
            this.TxtMaincode = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.ChkSlAccQty = new System.Windows.Forms.CheckBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtSubCode = new System.Windows.Forms.TextBox();
            this.timer1 = new System.Windows.Forms.Timer(this.components);
            this.GrpBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridItemApproval)).BeginInit();
            this.SuspendLayout();
            // 
            // ChkAppItem
            // 
            this.ChkAppItem.AutoSize = true;
            this.ChkAppItem.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkAppItem.Location = new System.Drawing.Point(1174, 26);
            this.ChkAppItem.Name = "ChkAppItem";
            this.ChkAppItem.Size = new System.Drawing.Size(117, 19);
            this.ChkAppItem.TabIndex = 2;
            this.ChkAppItem.Text = "Approved Item";
            this.ChkAppItem.UseVisualStyleBackColor = false;
            this.ChkAppItem.CheckedChanged += new System.EventHandler(this.ChkAppInd_CheckedChanged);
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
            this.GrpBox2.Controls.Add(this.GridItemApproval);
            this.GrpBox2.Controls.Add(this.BtnRefresh);
            this.GrpBox2.Controls.Add(this.BtnProcess);
            this.GrpBox2.Controls.Add(this.TxtSubName);
            this.GrpBox2.Controls.Add(this.label4);
            this.GrpBox2.Controls.Add(this.txtMainName);
            this.GrpBox2.Controls.Add(this.TxtMaincode);
            this.GrpBox2.Controls.Add(this.label3);
            this.GrpBox2.Controls.Add(this.TxtItemName);
            this.GrpBox2.Controls.Add(this.TxtItemCode);
            this.GrpBox2.Controls.Add(this.label2);
            this.GrpBox2.Controls.Add(this.label1);
            this.GrpBox2.Controls.Add(this.ChkSlAccQty);
            this.GrpBox2.Controls.Add(this.BtnCancel);
            this.GrpBox2.Controls.Add(this.BtnSubmit);
            this.GrpBox2.Controls.Add(this.ChkAppItem);
            this.GrpBox2.Controls.Add(this.TxtSubCode);
            this.GrpBox2.Location = new System.Drawing.Point(4, -3);
            this.GrpBox2.Name = "GrpBox2";
            this.GrpBox2.Size = new System.Drawing.Size(1296, 530);
            this.GrpBox2.TabIndex = 0;
            this.GrpBox2.TabStop = false;
            // 
            // GridItemApproval
            // 
            this.GridItemApproval.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GridItemApproval.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GridItemApproval.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.GridItemApproval.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.Light3D;
            this.GridItemApproval.ColumnInfo = resources.GetString("GridItemApproval.ColumnInfo");
            this.GridItemApproval.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridItemApproval.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridItemApproval.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridItemApproval.Location = new System.Drawing.Point(13, 58);
            this.GridItemApproval.Name = "GridItemApproval";
            this.GridItemApproval.Rows.Count = 2;
            this.GridItemApproval.Rows.DefaultSize = 20;
            this.GridItemApproval.Size = new System.Drawing.Size(1263, 426);
            this.GridItemApproval.StyleInfo = resources.GetString("GridItemApproval.StyleInfo");
            this.GridItemApproval.TabIndex = 3;
            this.GridItemApproval.Click += new System.EventHandler(this.GridItemApproval_Click);
            this.GridItemApproval.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GridItemApproval_MouseClick);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.White;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(992, 19);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 17;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(915, 19);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 16;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // TxtSubName
            // 
            this.TxtSubName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubName.Location = new System.Drawing.Point(715, 24);
            this.TxtSubName.Name = "TxtSubName";
            this.TxtSubName.Size = new System.Drawing.Size(182, 21);
            this.TxtSubName.TabIndex = 14;
            this.TxtSubName.DoubleClick += new System.EventHandler(this.TxtSubName_DoubleClick);
            this.TxtSubName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSubName_KeyDown);
            this.TxtSubName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSubName_KeyPress);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(640, 26);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(72, 15);
            this.label4.TabIndex = 13;
            this.label4.Text = "Sub Group :";
            // 
            // txtMainName
            // 
            this.txtMainName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtMainName.Location = new System.Drawing.Point(442, 23);
            this.txtMainName.Name = "txtMainName";
            this.txtMainName.Size = new System.Drawing.Size(191, 21);
            this.txtMainName.TabIndex = 12;
            this.txtMainName.DoubleClick += new System.EventHandler(this.txtMainName_DoubleClick);
            this.txtMainName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtMainName_KeyDown);
            this.txtMainName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtMainName_KeyPress);
            // 
            // TxtMaincode
            // 
            this.TxtMaincode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMaincode.Location = new System.Drawing.Point(442, 23);
            this.TxtMaincode.Name = "TxtMaincode";
            this.TxtMaincode.Size = new System.Drawing.Size(43, 21);
            this.TxtMaincode.TabIndex = 11;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(361, 25);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(78, 15);
            this.label3.TabIndex = 10;
            this.label3.Text = "Main Group :";
            this.label3.Click += new System.EventHandler(this.label3_Click);
            // 
            // TxtItemName
            // 
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Location = new System.Drawing.Point(171, 23);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.Size = new System.Drawing.Size(184, 21);
            this.TxtItemName.TabIndex = 9;
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Location = new System.Drawing.Point(79, 23);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.Size = new System.Drawing.Size(95, 21);
            this.TxtItemCode.TabIndex = 8;
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(7, 25);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(69, 15);
            this.label2.TabIndex = 7;
            this.label2.Text = "Item Code :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(3, 21);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(0, 15);
            this.label1.TabIndex = 6;
            // 
            // ChkSlAccQty
            // 
            this.ChkSlAccQty.AutoSize = true;
            this.ChkSlAccQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkSlAccQty.ForeColor = System.Drawing.Color.Black;
            this.ChkSlAccQty.Location = new System.Drawing.Point(1074, 26);
            this.ChkSlAccQty.Name = "ChkSlAccQty";
            this.ChkSlAccQty.Size = new System.Drawing.Size(86, 19);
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
            this.BtnCancel.Location = new System.Drawing.Point(637, 490);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 5;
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
            this.BtnSubmit.Location = new System.Drawing.Point(559, 490);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 4;
            this.BtnSubmit.Text = "&Approve";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtSubCode
            // 
            this.TxtSubCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubCode.Location = new System.Drawing.Point(742, 24);
            this.TxtSubCode.Name = "TxtSubCode";
            this.TxtSubCode.Size = new System.Drawing.Size(43, 21);
            this.TxtSubCode.TabIndex = 15;
            // 
            // timer1
            // 
            this.timer1.Interval = 1;
            // 
            // FrmItemApproval
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1301, 528);
            this.Controls.Add(this.GrpBox2);
            this.Controls.Add(this.LblMand);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmItemApproval";
            this.SizeGripStyle = System.Windows.Forms.SizeGripStyle.Show;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Item Approval";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmItemApproval_FormClosing);
            this.Load += new System.EventHandler(this.FrmItemApproval_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmItemApproval_KeyPress);
            this.GrpBox2.ResumeLayout(false);
            this.GrpBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridItemApproval)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.CheckBox ChkAppItem;
        private System.Windows.Forms.Label LblMand;
        private System.Windows.Forms.GroupBox GrpBox2;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.CheckBox ChkSlAccQty;
        private C1.Win.C1FlexGrid.C1FlexGrid GridItemApproval;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.TextBox TxtSubCode;
        private System.Windows.Forms.TextBox TxtSubName;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox txtMainName;
        private System.Windows.Forms.TextBox TxtMaincode;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Timer timer1;
       // private ISmart.bin.Debug.Reports.CachedSlNoTTG cachedSlNoTTG1;
    }
}