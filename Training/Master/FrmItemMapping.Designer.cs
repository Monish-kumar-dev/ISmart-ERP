namespace SWOT_MFG
{
    partial class FrmItemMapping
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmItemMapping));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtSLName = new System.Windows.Forms.TextBox();
            this.TxtSLCode = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxTrainer = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.LblHlp = new System.Windows.Forms.Label();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxTrainer)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.LblHlp);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.TxtSLName);
            this.groupBox1.Controls.Add(this.TxtSLCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(762, 60);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(143, 20);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(124, 15);
            this.label3.TabIndex = 6818;
            this.label3.Text = "Storage Location :";
            // 
            // TxtSLName
            // 
            this.TxtSLName.BackColor = System.Drawing.Color.White;
            this.TxtSLName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLName.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLName.Location = new System.Drawing.Point(275, 20);
            this.TxtSLName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSLName.MaxLength = 10;
            this.TxtSLName.Name = "TxtSLName";
            this.TxtSLName.Size = new System.Drawing.Size(291, 20);
            this.TxtSLName.TabIndex = 6819;
            this.TxtSLName.Tag = "S Year";
            this.TxtSLName.TextChanged += new System.EventHandler(this.TxtSLName_TextChanged);
            this.TxtSLName.DoubleClick += new System.EventHandler(this.TxtSLName_DoubleClick);
            this.TxtSLName.Enter += new System.EventHandler(this.TxtSLName_Enter);
            this.TxtSLName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSLName_KeyDown);
            this.TxtSLName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSLName_KeyPress);
            this.TxtSLName.Leave += new System.EventHandler(this.TxtSLName_Leave);
            // 
            // TxtSLCode
            // 
            this.TxtSLCode.BackColor = System.Drawing.Color.White;
            this.TxtSLCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLCode.Location = new System.Drawing.Point(275, 20);
            this.TxtSLCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSLCode.MaxLength = 10;
            this.TxtSLCode.Name = "TxtSLCode";
            this.TxtSLCode.Size = new System.Drawing.Size(103, 20);
            this.TxtSLCode.TabIndex = 6820;
            this.TxtSLCode.Tag = "S Year";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FlxTrainer);
            this.groupBox2.Location = new System.Drawing.Point(3, 57);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(761, 288);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FlxTrainer
            // 
            this.FlxTrainer.ColumnInfo = resources.GetString("FlxTrainer.ColumnInfo");
            this.FlxTrainer.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxTrainer.Location = new System.Drawing.Point(3, 16);
            this.FlxTrainer.Name = "FlxTrainer";
            this.FlxTrainer.Rows.Count = 2;
            this.FlxTrainer.Rows.DefaultSize = 19;
            this.FlxTrainer.Size = new System.Drawing.Size(755, 269);
            this.FlxTrainer.TabIndex = 2;
            this.FlxTrainer.Tag = "SSOO";
            this.FlxTrainer.DoubleClick += new System.EventHandler(this.FlxTrainer_DoubleClick);
            this.FlxTrainer.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxTrainer_KeyDown);
            this.FlxTrainer.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxTrainer_KeyPress);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(302, 357);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 22;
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
            this.BtnCancel.Location = new System.Drawing.Point(385, 357);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 23;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // LblHlp
            // 
            this.LblHlp.AutoSize = true;
            this.LblHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblHlp.Location = new System.Drawing.Point(571, 24);
            this.LblHlp.Name = "LblHlp";
            this.LblHlp.Size = new System.Drawing.Size(48, 13);
            this.LblHlp.TabIndex = 19719;
            this.LblHlp.Text = "Press F1";
            // 
            // FrmItemMapping
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(762, 404);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmItemMapping";
            this.Text = "Storage Item Mapping";
            this.Load += new System.EventHandler(this.FrmItemMapping_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxTrainer)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtSLName;
        private System.Windows.Forms.TextBox TxtSLCode;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxTrainer;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblHlp;
    }
}