namespace SWOT_MFG
{
    partial class FrmActualPrograms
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmActualPrograms));
            this.FlxActual = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.pictureBox1 = new System.Windows.Forms.PictureBox();
            ((System.ComponentModel.ISupportInitialize)(this.FlxActual)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).BeginInit();
            this.SuspendLayout();
            // 
            // FlxActual
            // 
            this.FlxActual.BackColor = System.Drawing.Color.Gainsboro;
            this.FlxActual.ColumnInfo = "4,1,0,0,0,95,Columns:1{Width:200;AllowEditing:False;}\t2{Width:100;AllowEditing:Fa" +
    "lse;}\t3{Width:50;AllowEditing:False;}\t";
            this.FlxActual.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxActual.Location = new System.Drawing.Point(0, 30);
            this.FlxActual.Name = "FlxActual";
            this.FlxActual.Rows.Count = 1;
            this.FlxActual.Rows.DefaultSize = 19;
            this.FlxActual.Size = new System.Drawing.Size(375, 231);
            this.FlxActual.StyleInfo = resources.GetString("FlxActual.StyleInfo");
            this.FlxActual.TabIndex = 0;
            // 
            // pictureBox1
            // 
            this.pictureBox1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("pictureBox1.BackgroundImage")));
            this.pictureBox1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.pictureBox1.Location = new System.Drawing.Point(342, 2);
            this.pictureBox1.Name = "pictureBox1";
            this.pictureBox1.Size = new System.Drawing.Size(33, 25);
            this.pictureBox1.TabIndex = 1;
            this.pictureBox1.TabStop = false;
            this.pictureBox1.Click += new System.EventHandler(this.pictureBox1_Click);
            // 
            // FrmActualPrograms
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(375, 263);
            this.Controls.Add(this.pictureBox1);
            this.Controls.Add(this.FlxActual);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
            this.Name = "FrmActualPrograms";
            this.Text = "FrmActualPrograms";
            this.Load += new System.EventHandler(this.FrmActualPrograms_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlxActual)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid FlxActual;
        private System.Windows.Forms.PictureBox pictureBox1;
    }
}