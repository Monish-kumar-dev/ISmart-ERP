namespace SWOT_MFG
{
    partial class FrmTrainingCalendarReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTrainingCalendarReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.button2 = new System.Windows.Forms.Button();
            this.BtnAction = new System.Windows.Forms.Button();
            this.button3 = new System.Windows.Forms.Button();
            this.ChkMainGroupAll = new System.Windows.Forms.CheckBox();
            this.ChkListMainGroup = new System.Windows.Forms.CheckedListBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.txtyear = new System.Windows.Forms.TextBox();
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
            this.groupBox1.Controls.Add(this.button2);
            this.groupBox1.Controls.Add(this.BtnAction);
            this.groupBox1.Controls.Add(this.button3);
            this.groupBox1.Controls.Add(this.ChkMainGroupAll);
            this.groupBox1.Controls.Add(this.ChkListMainGroup);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.txtyear);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(956, 90);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // button2
            // 
            this.button2.Image = ((System.Drawing.Image)(resources.GetObject("button2.Image")));
            this.button2.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button2.Location = new System.Drawing.Point(883, 29);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(67, 35);
            this.button2.TabIndex = 6831;
            this.button2.Text = "Export";
            this.button2.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button2.UseVisualStyleBackColor = true;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // BtnAction
            // 
            this.BtnAction.Image = ((System.Drawing.Image)(resources.GetObject("BtnAction.Image")));
            this.BtnAction.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnAction.Location = new System.Drawing.Point(737, 29);
            this.BtnAction.Name = "BtnAction";
            this.BtnAction.Size = new System.Drawing.Size(67, 35);
            this.BtnAction.TabIndex = 6829;
            this.BtnAction.Text = "Action";
            this.BtnAction.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnAction.UseVisualStyleBackColor = true;
            this.BtnAction.Click += new System.EventHandler(this.BtnAction_Click);
            // 
            // button3
            // 
            this.button3.Image = ((System.Drawing.Image)(resources.GetObject("button3.Image")));
            this.button3.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button3.Location = new System.Drawing.Point(810, 29);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(67, 35);
            this.button3.TabIndex = 6830;
            this.button3.Text = "Refresh";
            this.button3.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button3.UseVisualStyleBackColor = true;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // ChkMainGroupAll
            // 
            this.ChkMainGroupAll.AutoSize = true;
            this.ChkMainGroupAll.Location = new System.Drawing.Point(258, 43);
            this.ChkMainGroupAll.Name = "ChkMainGroupAll";
            this.ChkMainGroupAll.Size = new System.Drawing.Size(37, 17);
            this.ChkMainGroupAll.TabIndex = 6828;
            this.ChkMainGroupAll.Text = "All";
            this.ChkMainGroupAll.UseVisualStyleBackColor = true;
            this.ChkMainGroupAll.CheckedChanged += new System.EventHandler(this.ChkMainGroupAll_CheckedChanged);
            // 
            // ChkListMainGroup
            // 
            this.ChkListMainGroup.FormattingEnabled = true;
            this.ChkListMainGroup.Location = new System.Drawing.Point(301, 16);
            this.ChkListMainGroup.Name = "ChkListMainGroup";
            this.ChkListMainGroup.ScrollAlwaysVisible = true;
            this.ChkListMainGroup.Size = new System.Drawing.Size(172, 64);
            this.ChkListMainGroup.TabIndex = 6827;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(230, 19);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(67, 15);
            this.label2.TabIndex = 6826;
            this.label2.Text = "Programs :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(39, 19);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(38, 15);
            this.label3.TabIndex = 6820;
            this.label3.Text = "Year :";
            // 
            // txtyear
            // 
            this.txtyear.BackColor = System.Drawing.Color.White;
            this.txtyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtyear.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtyear.Location = new System.Drawing.Point(79, 18);
            this.txtyear.Margin = new System.Windows.Forms.Padding(4);
            this.txtyear.MaxLength = 10;
            this.txtyear.Name = "txtyear";
            this.txtyear.Size = new System.Drawing.Size(103, 20);
            this.txtyear.TabIndex = 6821;
            this.txtyear.Tag = "S Year";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(186, 21);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 6822;
            this.label1.Text = "*";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FLXMaintenPlanActual);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 90);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(956, 440);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FLXMaintenPlanActual
            // 
            this.FLXMaintenPlanActual.BackColorFixed = System.Drawing.Color.SlateBlue;
            this.FLXMaintenPlanActual.ColumnInfo = resources.GetString("FLXMaintenPlanActual.ColumnInfo");
            this.FLXMaintenPlanActual.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FLXMaintenPlanActual.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold);
            this.FLXMaintenPlanActual.ForeColorFixed = System.Drawing.Color.White;
            this.FLXMaintenPlanActual.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FLXMaintenPlanActual.Location = new System.Drawing.Point(3, 16);
            this.FLXMaintenPlanActual.Name = "FLXMaintenPlanActual";
            this.FLXMaintenPlanActual.NodeClosedPicture = null;
            this.FLXMaintenPlanActual.NodeOpenPicture = null;
            this.FLXMaintenPlanActual.OutlineCol = -1;
            this.FLXMaintenPlanActual.Size = new System.Drawing.Size(950, 421);
            this.FLXMaintenPlanActual.StyleInfo = resources.GetString("FLXMaintenPlanActual.StyleInfo");
            this.FLXMaintenPlanActual.TabIndex = 2;
            this.FLXMaintenPlanActual.TreeColor = System.Drawing.Color.DarkGray;
            this.FLXMaintenPlanActual.WordWrap = true;
            // 
            // FrmTrainingCalendarReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(956, 530);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTrainingCalendarReport";
            this.Text = "Training Calendar Report";
            this.Load += new System.EventHandler(this.FrmTrainingCalendarReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FLXMaintenPlanActual)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox txtyear;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.CheckBox ChkMainGroupAll;
        private System.Windows.Forms.CheckedListBox ChkListMainGroup;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button BtnAction;
        private System.Windows.Forms.Button button3;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FLXMaintenPlanActual;
    }
}