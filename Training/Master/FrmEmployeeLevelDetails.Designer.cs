namespace SWOT_MFG
{
    partial class FrmEmployeeLevelDetails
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmEmployeeLevelDetails));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.FlxEmployeeLevel = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxEmployeeLevel)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.FlxEmployeeLevel);
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(988, 464);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // FlxEmployeeLevel
            // 
            this.FlxEmployeeLevel.BackColor = System.Drawing.Color.White;
            this.FlxEmployeeLevel.BackColorAlternate = System.Drawing.Color.LightGoldenrodYellow;
            this.FlxEmployeeLevel.BackColorBkg = System.Drawing.Color.Gainsboro;
            this.FlxEmployeeLevel.BackColorFixed = System.Drawing.Color.LightGray;
            this.FlxEmployeeLevel.BackColorSel = System.Drawing.Color.DarkSlateBlue;
            this.FlxEmployeeLevel.ColumnInfo = "10,1,0,0,0,95,Columns:";
            this.FlxEmployeeLevel.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxEmployeeLevel.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.FlxEmployeeLevel.ForeColor = System.Drawing.Color.DarkSlateBlue;
            this.FlxEmployeeLevel.ForeColorFixed = System.Drawing.Color.Black;
            this.FlxEmployeeLevel.ForeColorSel = System.Drawing.Color.GhostWhite;
            this.FlxEmployeeLevel.GridColor = System.Drawing.Color.Black;
            this.FlxEmployeeLevel.GridColorFixed = System.Drawing.Color.Black;
            this.FlxEmployeeLevel.Location = new System.Drawing.Point(3, 16);
            this.FlxEmployeeLevel.Name = "FlxEmployeeLevel";
            this.FlxEmployeeLevel.NodeClosedPicture = null;
            this.FlxEmployeeLevel.NodeOpenPicture = null;
            this.FlxEmployeeLevel.OutlineCol = -1;
            this.FlxEmployeeLevel.Size = new System.Drawing.Size(982, 445);
            this.FlxEmployeeLevel.StyleInfo = resources.GetString("FlxEmployeeLevel.StyleInfo");
            this.FlxEmployeeLevel.TabIndex = 0;
            this.FlxEmployeeLevel.TreeColor = System.Drawing.Color.DarkGray;
            this.FlxEmployeeLevel.DoubleClick += new System.EventHandler(this.FlxEmployeeLevel_DoubleClick);
            this.FlxEmployeeLevel.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxEmployeeLevel_KeyDown);
            this.FlxEmployeeLevel.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxEmployeeLevel_KeyPress);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(496, 469);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 284;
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
            this.BtnSubmit.Location = new System.Drawing.Point(418, 469);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 283;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // FrmEmployeeLevelDetails
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(988, 505);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmEmployeeLevelDetails";
            this.Tag = "Employee Level Details";
            this.Text = "Employee Level Details";
            this.Load += new System.EventHandler(this.FrmEmployeeLevelDetails_Load);
            this.groupBox1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxEmployeeLevel)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxEmployeeLevel;
    }
}