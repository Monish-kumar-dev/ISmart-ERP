namespace SWOT_MFG
{
    partial class FrmProgramMasterReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProgramMasterReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.button2 = new System.Windows.Forms.Button();
            this.BtnAction = new System.Windows.Forms.Button();
            this.button3 = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtProgramName = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FLXMaintenPlanActual = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.LblF1Help = new System.Windows.Forms.Label();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FLXMaintenPlanActual)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.LblF1Help);
            this.groupBox1.Controls.Add(this.button2);
            this.groupBox1.Controls.Add(this.BtnAction);
            this.groupBox1.Controls.Add(this.button3);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.TxtProgramName);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(918, 64);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // button2
            // 
            this.button2.Image = ((System.Drawing.Image)(resources.GetObject("button2.Image")));
            this.button2.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button2.Location = new System.Drawing.Point(839, 19);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(67, 35);
            this.button2.TabIndex = 6834;
            this.button2.Text = "Export";
            this.button2.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button2.UseVisualStyleBackColor = true;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // BtnAction
            // 
            this.BtnAction.Image = ((System.Drawing.Image)(resources.GetObject("BtnAction.Image")));
            this.BtnAction.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnAction.Location = new System.Drawing.Point(693, 19);
            this.BtnAction.Name = "BtnAction";
            this.BtnAction.Size = new System.Drawing.Size(67, 35);
            this.BtnAction.TabIndex = 6832;
            this.BtnAction.Text = "Action";
            this.BtnAction.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnAction.UseVisualStyleBackColor = true;
            this.BtnAction.Click += new System.EventHandler(this.BtnAction_Click);
            // 
            // button3
            // 
            this.button3.Image = ((System.Drawing.Image)(resources.GetObject("button3.Image")));
            this.button3.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button3.Location = new System.Drawing.Point(766, 19);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(67, 35);
            this.button3.TabIndex = 6833;
            this.button3.Text = "Refresh";
            this.button3.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button3.UseVisualStyleBackColor = true;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(133, 25);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(98, 15);
            this.label3.TabIndex = 6822;
            this.label3.Text = "Program Name :";
            // 
            // TxtProgramName
            // 
            this.TxtProgramName.BackColor = System.Drawing.Color.White;
            this.TxtProgramName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProgramName.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProgramName.Location = new System.Drawing.Point(234, 23);
            this.TxtProgramName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtProgramName.MaxLength = 10;
            this.TxtProgramName.Name = "TxtProgramName";
            this.TxtProgramName.Size = new System.Drawing.Size(317, 20);
            this.TxtProgramName.TabIndex = 6823;
            this.TxtProgramName.Tag = "";
            this.TxtProgramName.DoubleClick += new System.EventHandler(this.TxtProgramName_DoubleClick);
            this.TxtProgramName.Enter += new System.EventHandler(this.TxtProgramName_Enter);
            this.TxtProgramName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProgramName_KeyDown);
            this.TxtProgramName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProgramName_KeyPress);
            this.TxtProgramName.Leave += new System.EventHandler(this.TxtProgramName_Leave);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FLXMaintenPlanActual);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 64);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(918, 585);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FLXMaintenPlanActual
            // 
            this.FLXMaintenPlanActual.BackColorFixed = System.Drawing.Color.SlateBlue;
            this.FLXMaintenPlanActual.ColumnInfo = "10,0,0,0,0,95,Columns:";
            this.FLXMaintenPlanActual.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FLXMaintenPlanActual.FixedCols = 0;
            this.FLXMaintenPlanActual.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FLXMaintenPlanActual.ForeColorFixed = System.Drawing.Color.White;
            this.FLXMaintenPlanActual.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FLXMaintenPlanActual.Location = new System.Drawing.Point(3, 16);
            this.FLXMaintenPlanActual.Name = "FLXMaintenPlanActual";
            this.FLXMaintenPlanActual.NodeClosedPicture = null;
            this.FLXMaintenPlanActual.NodeOpenPicture = null;
            this.FLXMaintenPlanActual.OutlineCol = -1;
            this.FLXMaintenPlanActual.Size = new System.Drawing.Size(912, 566);
            this.FLXMaintenPlanActual.StyleInfo = resources.GetString("FLXMaintenPlanActual.StyleInfo");
            this.FLXMaintenPlanActual.TabIndex = 3;
            this.FLXMaintenPlanActual.TreeColor = System.Drawing.Color.DarkGray;
            this.FLXMaintenPlanActual.WordWrap = true;
            // 
            // LblF1Help
            // 
            this.LblF1Help.AutoSize = true;
            this.LblF1Help.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF1Help.ForeColor = System.Drawing.Color.Blue;
            this.LblF1Help.Location = new System.Drawing.Point(555, 25);
            this.LblF1Help.Name = "LblF1Help";
            this.LblF1Help.Size = new System.Drawing.Size(55, 15);
            this.LblF1Help.TabIndex = 124177;
            this.LblF1Help.Text = "Press F1";
            this.LblF1Help.Visible = false;
            // 
            // FrmProgramMasterReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(918, 649);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProgramMasterReport";
            this.Text = "Program Master Report";
            this.Load += new System.EventHandler(this.FrmProgramMasterReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FLXMaintenPlanActual)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FLXMaintenPlanActual;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtProgramName;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button BtnAction;
        private System.Windows.Forms.Button button3;
        private System.Windows.Forms.Label LblF1Help;
    }
}