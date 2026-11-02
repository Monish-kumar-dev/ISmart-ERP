namespace SWOT_MFG
{
    partial class FrmExpenseMapping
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmExpenseMapping));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.LblAccCode = new System.Windows.Forms.Label();
            this.LblDeptHlp = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCan = new System.Windows.Forms.Button();
            this.TxtAccName = new System.Windows.Forms.TextBox();
            this.TxtAccCode = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.txtexpensecode = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtExpenseName = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtDeptName = new System.Windows.Forms.TextBox();
            this.TxtDeptCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GrdTrial = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTrial)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.LblAccCode);
            this.groupBox1.Controls.Add(this.LblDeptHlp);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.BtnCan);
            this.groupBox1.Controls.Add(this.TxtAccName);
            this.groupBox1.Controls.Add(this.TxtAccCode);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.txtexpensecode);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.TxtExpenseName);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtDeptName);
            this.groupBox1.Controls.Add(this.TxtDeptCode);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(739, 118);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // LblAccCode
            // 
            this.LblAccCode.AutoSize = true;
            this.LblAccCode.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAccCode.ForeColor = System.Drawing.Color.Blue;
            this.LblAccCode.Location = new System.Drawing.Point(683, 47);
            this.LblAccCode.Name = "LblAccCode";
            this.LblAccCode.Size = new System.Drawing.Size(51, 14);
            this.LblAccCode.TabIndex = 19789;
            this.LblAccCode.Text = "Press F1";
            // 
            // LblDeptHlp
            // 
            this.LblDeptHlp.AutoSize = true;
            this.LblDeptHlp.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeptHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblDeptHlp.Location = new System.Drawing.Point(320, 20);
            this.LblDeptHlp.Name = "LblDeptHlp";
            this.LblDeptHlp.Size = new System.Drawing.Size(51, 14);
            this.LblDeptHlp.TabIndex = 19788;
            this.LblDeptHlp.Text = "Press F1";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(293, 83);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 10;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCan
            // 
            this.BtnCan.BackColor = System.Drawing.Color.White;
            this.BtnCan.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCan.BackgroundImage")));
            this.BtnCan.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCan.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCan.ForeColor = System.Drawing.Color.White;
            this.BtnCan.Location = new System.Drawing.Point(371, 83);
            this.BtnCan.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnCan.Name = "BtnCan";
            this.BtnCan.Size = new System.Drawing.Size(75, 30);
            this.BtnCan.TabIndex = 11;
            this.BtnCan.Text = "&Cancel";
            this.BtnCan.UseVisualStyleBackColor = false;
            this.BtnCan.Click += new System.EventHandler(this.BtnCan_Click);
            // 
            // TxtAccName
            // 
            this.TxtAccName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccName.Location = new System.Drawing.Point(471, 44);
            this.TxtAccName.Name = "TxtAccName";
            this.TxtAccName.Size = new System.Drawing.Size(209, 20);
            this.TxtAccName.TabIndex = 9;
            this.TxtAccName.DoubleClick += new System.EventHandler(this.TxtAccName_DoubleClick);
            this.TxtAccName.Enter += new System.EventHandler(this.TxtAccName_Enter);
            this.TxtAccName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtAccName_KeyDown);
            this.TxtAccName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtAccName_KeyPress);
            this.TxtAccName.Leave += new System.EventHandler(this.TxtAccName_Leave);
            // 
            // TxtAccCode
            // 
            this.TxtAccCode.Location = new System.Drawing.Point(471, 44);
            this.TxtAccCode.Name = "TxtAccCode";
            this.TxtAccCode.Size = new System.Drawing.Size(100, 20);
            this.TxtAccCode.TabIndex = 8;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Times New Roman", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(377, 47);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(91, 15);
            this.label4.TabIndex = 7;
            this.label4.Text = "Account Code :";
            // 
            // txtexpensecode
            // 
            this.txtexpensecode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtexpensecode.Location = new System.Drawing.Point(471, 18);
            this.txtexpensecode.Name = "txtexpensecode";
            this.txtexpensecode.ReadOnly = true;
            this.txtexpensecode.Size = new System.Drawing.Size(123, 20);
            this.txtexpensecode.TabIndex = 6;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Times New Roman", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(385, 19);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(83, 15);
            this.label3.TabIndex = 5;
            this.label3.Text = "Budget Code :";
            // 
            // TxtExpenseName
            // 
            this.TxtExpenseName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtExpenseName.Location = new System.Drawing.Point(97, 45);
            this.TxtExpenseName.Name = "TxtExpenseName";
            this.TxtExpenseName.Size = new System.Drawing.Size(219, 20);
            this.TxtExpenseName.TabIndex = 4;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Times New Roman", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(9, 47);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(85, 15);
            this.label2.TabIndex = 3;
            this.label2.Text = "Budget Name :";
            // 
            // TxtDeptName
            // 
            this.TxtDeptName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeptName.Location = new System.Drawing.Point(97, 17);
            this.TxtDeptName.Name = "TxtDeptName";
            this.TxtDeptName.Size = new System.Drawing.Size(219, 20);
            this.TxtDeptName.TabIndex = 2;
            this.TxtDeptName.DoubleClick += new System.EventHandler(this.TxtDeptName_DoubleClick);
            this.TxtDeptName.Enter += new System.EventHandler(this.TxtDeptName_Enter);
            this.TxtDeptName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDeptName_KeyDown);
            this.TxtDeptName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDeptName_KeyPress);
            this.TxtDeptName.Leave += new System.EventHandler(this.TxtDeptName_Leave);
            // 
            // TxtDeptCode
            // 
            this.TxtDeptCode.Location = new System.Drawing.Point(97, 17);
            this.TxtDeptCode.Name = "TxtDeptCode";
            this.TxtDeptCode.Size = new System.Drawing.Size(100, 20);
            this.TxtDeptCode.TabIndex = 1;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Times New Roman", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(19, 19);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(75, 15);
            this.label1.TabIndex = 0;
            this.label1.Text = "Department :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdTrial);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 118);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(739, 295);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GrdTrial
            // 
            this.GrdTrial.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.None;
            this.GrdTrial.AllowUserResizing = C1.Win.C1FlexGrid.Classic.AllowUserResizeSettings.flexResizeNone;
            this.GrdTrial.BackColor = System.Drawing.Color.Gainsboro;
            this.GrdTrial.BackColorAlternate = System.Drawing.Color.LightGray;
            this.GrdTrial.BackColorBkg = System.Drawing.Color.Silver;
            this.GrdTrial.BackColorFixed = System.Drawing.Color.MidnightBlue;
            this.GrdTrial.BackColorSel = System.Drawing.Color.CadetBlue;
            this.GrdTrial.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdTrial.Cols = 8;
            this.GrdTrial.ColumnInfo = resources.GetString("GrdTrial.ColumnInfo");
            this.GrdTrial.Editable = C1.Win.C1FlexGrid.Classic.EditableSettings.flexEDKbdMouse;
            this.GrdTrial.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold);
            this.GrdTrial.ForeColorFixed = System.Drawing.Color.White;
            this.GrdTrial.ForeColorSel = System.Drawing.Color.White;
            this.GrdTrial.GridColor = System.Drawing.Color.Black;
            this.GrdTrial.GridColorFixed = System.Drawing.Color.Black;
            this.GrdTrial.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdTrial.Location = new System.Drawing.Point(3, 16);
            this.GrdTrial.Name = "GrdTrial";
            this.GrdTrial.NodeClosedPicture = null;
            this.GrdTrial.NodeOpenPicture = null;
            this.GrdTrial.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.GrdTrial.OutlineCol = -1;
            this.GrdTrial.Rows = 1;
            this.GrdTrial.Size = new System.Drawing.Size(733, 276);
            this.GrdTrial.StyleInfo = resources.GetString("GrdTrial.StyleInfo");
            this.GrdTrial.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdTrial.TabBehavior = C1.Win.C1FlexGrid.Classic.TabBehaviorSettings.flexTabCells;
            this.GrdTrial.TabIndex = 445;
            this.GrdTrial.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.None;
            this.GrdTrial.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdTrial.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdTrial_MouseClick);
            // 
            // FrmExpenseMapping
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(739, 413);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmExpenseMapping";
            this.Tag = "Budget Mapping";
            this.Text = "Budget Mapping ";
            this.Load += new System.EventHandler(this.FrmExpenseMapping_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdTrial)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox txtexpensecode;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtExpenseName;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtDeptName;
        private System.Windows.Forms.TextBox TxtDeptCode;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.TextBox TxtAccName;
        private System.Windows.Forms.TextBox TxtAccCode;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCan;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdTrial;
        private System.Windows.Forms.Label LblAccCode;
        private System.Windows.Forms.Label LblDeptHlp;

    }
}