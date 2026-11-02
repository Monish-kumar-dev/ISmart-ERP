namespace SWOT_MFG
{
    partial class FrmScDcReturnableCopy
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmScDcReturnableCopy));
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.txtDcNo = new System.Windows.Forms.TextBox();
            this.txtScCode = new System.Windows.Forms.TextBox();
            this.txtScName = new System.Windows.Forms.TextBox();
            this.txtFrmDt = new System.Windows.Forms.TextBox();
            this.txtToDt = new System.Windows.Forms.TextBox();
            this.dTPic1 = new System.Windows.Forms.DateTimePicker();
            this.dTPic2 = new System.Windows.Forms.DateTimePicker();
            this.GridApproval = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.btn3 = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.GridApproval)).BeginInit();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(108, 17);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(41, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "DcNo :";
            this.label1.Click += new System.EventHandler(this.label1_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(70, 58);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(79, 13);
            this.label2.TabIndex = 1;
            this.label2.Text = "SubCon Code :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(374, 17);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(59, 13);
            this.label3.TabIndex = 2;
            this.label3.Text = "From Date:";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(568, 17);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(46, 13);
            this.label4.TabIndex = 3;
            this.label4.Text = "ToDate:";
            // 
            // txtDcNo
            // 
            this.txtDcNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtDcNo.Location = new System.Drawing.Point(151, 13);
            this.txtDcNo.Name = "txtDcNo";
            this.txtDcNo.Size = new System.Drawing.Size(145, 20);
            this.txtDcNo.TabIndex = 6;
            this.txtDcNo.DoubleClick += new System.EventHandler(this.txtDcNo_DoubleClick);
            this.txtDcNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtDcNo_KeyDown);
            this.txtDcNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtDcNo_KeyPress);
            // 
            // txtScCode
            // 
            this.txtScCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtScCode.Location = new System.Drawing.Point(152, 54);
            this.txtScCode.Name = "txtScCode";
            this.txtScCode.Size = new System.Drawing.Size(92, 20);
            this.txtScCode.TabIndex = 7;
            this.txtScCode.DoubleClick += new System.EventHandler(this.txtScCode_DoubleClick);
            this.txtScCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtScCode_KeyDown);
            this.txtScCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtScCode_KeyPress);
            // 
            // txtScName
            // 
            this.txtScName.BackColor = System.Drawing.Color.LightGray;
            this.txtScName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtScName.Location = new System.Drawing.Point(240, 54);
            this.txtScName.Name = "txtScName";
            this.txtScName.Size = new System.Drawing.Size(182, 20);
            this.txtScName.TabIndex = 8;
            // 
            // txtFrmDt
            // 
            this.txtFrmDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtFrmDt.Location = new System.Drawing.Point(435, 13);
            this.txtFrmDt.Name = "txtFrmDt";
            this.txtFrmDt.Size = new System.Drawing.Size(99, 20);
            this.txtFrmDt.TabIndex = 9;
            // 
            // txtToDt
            // 
            this.txtToDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtToDt.Location = new System.Drawing.Point(616, 13);
            this.txtToDt.Name = "txtToDt";
            this.txtToDt.Size = new System.Drawing.Size(97, 20);
            this.txtToDt.TabIndex = 10;
            // 
            // dTPic1
            // 
            this.dTPic1.Location = new System.Drawing.Point(516, 13);
            this.dTPic1.Name = "dTPic1";
            this.dTPic1.Size = new System.Drawing.Size(18, 20);
            this.dTPic1.TabIndex = 12;
            this.dTPic1.ValueChanged += new System.EventHandler(this.dTPic1_ValueChanged);
            // 
            // dTPic2
            // 
            this.dTPic2.Location = new System.Drawing.Point(696, 13);
            this.dTPic2.Name = "dTPic2";
            this.dTPic2.Size = new System.Drawing.Size(18, 20);
            this.dTPic2.TabIndex = 13;
            this.dTPic2.ValueChanged += new System.EventHandler(this.dTPic2_ValueChanged);
            // 
            // GridApproval
            // 
            this.GridApproval.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GridApproval.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GridApproval.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.GridApproval.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.Light3D;
            this.GridApproval.ColumnInfo = resources.GetString("GridApproval.ColumnInfo");
            this.GridApproval.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridApproval.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridApproval.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridApproval.Location = new System.Drawing.Point(15, 95);
            this.GridApproval.Name = "GridApproval";
            this.GridApproval.Rows.Count = 2;
            this.GridApproval.Rows.DefaultSize = 20;
            this.GridApproval.Size = new System.Drawing.Size(854, 230);
            this.GridApproval.StyleInfo = resources.GetString("GridApproval.StyleInfo");
            this.GridApproval.TabIndex = 14;
            this.GridApproval.Tag = "OOOOOOOOSSOOO";
            this.GridApproval.Click += new System.EventHandler(this.GridApproval_Click);
            this.GridApproval.DoubleClick += new System.EventHandler(this.GridApproval_DoubleClick);
            this.GridApproval.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GridApproval_KeyDown);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(350, 342);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 17;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(435, 342);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 18;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(763, 13);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 19;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.White;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(763, 55);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 20;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // btn3
            // 
            this.btn3.BackColor = System.Drawing.Color.White;
            this.btn3.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btn3.BackgroundImage")));
            this.btn3.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btn3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btn3.ForeColor = System.Drawing.Color.White;
            this.btn3.Location = new System.Drawing.Point(616, 55);
            this.btn3.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.btn3.Name = "btn3";
            this.btn3.Size = new System.Drawing.Size(98, 30);
            this.btn3.TabIndex = 21;
            this.btn3.Text = "&Export";
            this.btn3.UseVisualStyleBackColor = false;
            this.btn3.Click += new System.EventHandler(this.btn3_Click);
            // 
            // FrmScDcReturnableCopy
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(886, 398);
            this.Controls.Add(this.btn3);
            this.Controls.Add(this.BtnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.GridApproval);
            this.Controls.Add(this.dTPic2);
            this.Controls.Add(this.dTPic1);
            this.Controls.Add(this.txtToDt);
            this.Controls.Add(this.txtFrmDt);
            this.Controls.Add(this.txtScName);
            this.Controls.Add(this.txtScCode);
            this.Controls.Add(this.txtDcNo);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Name = "FrmScDcReturnableCopy";
            this.Text = "Sc Returnable Copy ";
            this.Load += new System.EventHandler(this.FrmScDcReturnableCopy_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GridApproval)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox txtDcNo;
        private System.Windows.Forms.TextBox txtScCode;
        private System.Windows.Forms.TextBox txtScName;
        private System.Windows.Forms.TextBox txtFrmDt;
        private System.Windows.Forms.TextBox txtToDt;
        private System.Windows.Forms.DateTimePicker dTPic1;
        private System.Windows.Forms.DateTimePicker dTPic2;
        private C1.Win.C1FlexGrid.C1FlexGrid GridApproval;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button btn3;
    }
}