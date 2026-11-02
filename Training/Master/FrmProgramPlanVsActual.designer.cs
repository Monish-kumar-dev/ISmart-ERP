namespace SWOT_MFG
{
    partial class FrmProgramPlanVsActual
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProgramPlanVsActual));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.ChkMainGroupAll = new System.Windows.Forms.CheckBox();
            this.lblMonth = new System.Windows.Forms.Label();
            this.ChkListMainGroup = new System.Windows.Forms.CheckedListBox();
            this.cbomonth = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.button2 = new System.Windows.Forms.Button();
            this.txtyear = new System.Windows.Forms.TextBox();
            this.BtnAction = new System.Windows.Forms.Button();
            this.lbls3 = new System.Windows.Forms.Label();
            this.button3 = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FLXMaintenPlanActual = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FLXMaintenPlanActual)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.ChkMainGroupAll);
            this.groupBox1.Controls.Add(this.lblMonth);
            this.groupBox1.Controls.Add(this.ChkListMainGroup);
            this.groupBox1.Controls.Add(this.cbomonth);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.button2);
            this.groupBox1.Controls.Add(this.txtyear);
            this.groupBox1.Controls.Add(this.BtnAction);
            this.groupBox1.Controls.Add(this.lbls3);
            this.groupBox1.Controls.Add(this.button3);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1067, 100);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // ChkMainGroupAll
            // 
            this.ChkMainGroupAll.AutoSize = true;
            this.ChkMainGroupAll.Location = new System.Drawing.Point(433, 40);
            this.ChkMainGroupAll.Name = "ChkMainGroupAll";
            this.ChkMainGroupAll.Size = new System.Drawing.Size(37, 17);
            this.ChkMainGroupAll.TabIndex = 6825;
            this.ChkMainGroupAll.Text = "All";
            this.ChkMainGroupAll.UseVisualStyleBackColor = true;
            this.ChkMainGroupAll.CheckedChanged += new System.EventHandler(this.ChkMainGroupAll_CheckedChanged);
            // 
            // lblMonth
            // 
            this.lblMonth.AutoSize = true;
            this.lblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblMonth.Location = new System.Drawing.Point(13, 17);
            this.lblMonth.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblMonth.Name = "lblMonth";
            this.lblMonth.Size = new System.Drawing.Size(48, 15);
            this.lblMonth.TabIndex = 6815;
            this.lblMonth.Text = "Month :";
            // 
            // ChkListMainGroup
            // 
            this.ChkListMainGroup.FormattingEnabled = true;
            this.ChkListMainGroup.Location = new System.Drawing.Point(476, 13);
            this.ChkListMainGroup.Name = "ChkListMainGroup";
            this.ChkListMainGroup.ScrollAlwaysVisible = true;
            this.ChkListMainGroup.Size = new System.Drawing.Size(172, 64);
            this.ChkListMainGroup.TabIndex = 6824;
            // 
            // cbomonth
            // 
            this.cbomonth.BackColor = System.Drawing.Color.White;
            this.cbomonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cbomonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cbomonth.FormattingEnabled = true;
            this.cbomonth.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.cbomonth.Items.AddRange(new object[] {
            "Jan",
            "Feb",
            "Mar",
            "Apr",
            "May",
            "Jun",
            "Jul",
            "Aug",
            "Sep",
            "Oct",
            "Nov",
            "Dec"});
            this.cbomonth.Location = new System.Drawing.Point(76, 14);
            this.cbomonth.Margin = new System.Windows.Forms.Padding(4);
            this.cbomonth.Name = "cbomonth";
            this.cbomonth.Size = new System.Drawing.Size(98, 23);
            this.cbomonth.TabIndex = 6814;
            this.cbomonth.TabStop = false;
            this.cbomonth.Tag = "";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(405, 16);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(67, 15);
            this.label2.TabIndex = 6823;
            this.label2.Text = "Programs :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(193, 17);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(38, 15);
            this.label3.TabIndex = 6816;
            this.label3.Text = "Year :";
            // 
            // button2
            // 
            this.button2.Image = ((System.Drawing.Image)(resources.GetObject("button2.Image")));
            this.button2.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button2.Location = new System.Drawing.Point(982, 27);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(67, 35);
            this.button2.TabIndex = 6822;
            this.button2.Text = "Export";
            this.button2.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button2.UseVisualStyleBackColor = true;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // txtyear
            // 
            this.txtyear.BackColor = System.Drawing.Color.White;
            this.txtyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtyear.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtyear.Location = new System.Drawing.Point(233, 16);
            this.txtyear.Margin = new System.Windows.Forms.Padding(4);
            this.txtyear.MaxLength = 10;
            this.txtyear.Name = "txtyear";
            this.txtyear.Size = new System.Drawing.Size(103, 20);
            this.txtyear.TabIndex = 6817;
            this.txtyear.Tag = "S Year";
            // 
            // BtnAction
            // 
            this.BtnAction.Image = ((System.Drawing.Image)(resources.GetObject("BtnAction.Image")));
            this.BtnAction.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnAction.Location = new System.Drawing.Point(836, 27);
            this.BtnAction.Name = "BtnAction";
            this.BtnAction.Size = new System.Drawing.Size(67, 35);
            this.BtnAction.TabIndex = 6820;
            this.BtnAction.Text = "Action";
            this.BtnAction.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnAction.UseVisualStyleBackColor = true;
            this.BtnAction.Click += new System.EventHandler(this.BtnAction_Click);
            // 
            // lbls3
            // 
            this.lbls3.AutoSize = true;
            this.lbls3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls3.ForeColor = System.Drawing.Color.Blue;
            this.lbls3.Location = new System.Drawing.Point(60, 20);
            this.lbls3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lbls3.Name = "lbls3";
            this.lbls3.Size = new System.Drawing.Size(12, 15);
            this.lbls3.TabIndex = 6818;
            this.lbls3.Text = "*";
            // 
            // button3
            // 
            this.button3.Image = ((System.Drawing.Image)(resources.GetObject("button3.Image")));
            this.button3.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button3.Location = new System.Drawing.Point(909, 27);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(67, 35);
            this.button3.TabIndex = 6821;
            this.button3.Text = "Refresh";
            this.button3.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button3.UseVisualStyleBackColor = true;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(340, 19);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 6819;
            this.label1.Text = "*";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FLXMaintenPlanActual);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 100);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1067, 427);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FLXMaintenPlanActual
            // 
            this.FLXMaintenPlanActual.BackColorFixed = System.Drawing.Color.SlateBlue;
            this.FLXMaintenPlanActual.ColumnInfo = "10,1,0,0,0,95,Columns:";
            this.FLXMaintenPlanActual.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FLXMaintenPlanActual.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold);
            this.FLXMaintenPlanActual.ForeColorFixed = System.Drawing.Color.White;
            this.FLXMaintenPlanActual.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FLXMaintenPlanActual.Location = new System.Drawing.Point(3, 16);
            this.FLXMaintenPlanActual.Name = "FLXMaintenPlanActual";
            this.FLXMaintenPlanActual.NodeClosedPicture = null;
            this.FLXMaintenPlanActual.NodeOpenPicture = null;
            this.FLXMaintenPlanActual.OutlineCol = -1;
            this.FLXMaintenPlanActual.Size = new System.Drawing.Size(1061, 408);
            this.FLXMaintenPlanActual.StyleInfo = resources.GetString("FLXMaintenPlanActual.StyleInfo");
            this.FLXMaintenPlanActual.TabIndex = 1;
            this.FLXMaintenPlanActual.TreeColor = System.Drawing.Color.DarkGray;
            this.FLXMaintenPlanActual.WordWrap = true;
            // 
            // FrmProgramPlanVsActual
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1067, 527);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProgramPlanVsActual";
            this.Text = "Program Plan Vs Actual";
            this.Load += new System.EventHandler(this.FrmProgramPlanVsActual_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FLXMaintenPlanActual)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.CheckBox ChkMainGroupAll;
        private System.Windows.Forms.CheckedListBox ChkListMainGroup;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button BtnAction;
        private System.Windows.Forms.Button button3;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label lbls3;
        private System.Windows.Forms.TextBox txtyear;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.ComboBox cbomonth;
        private System.Windows.Forms.Label lblMonth;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FLXMaintenPlanActual;
    }
}