namespace SWOT_MFG
{
    partial class FrmGSTPopUp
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmGSTPopUp));
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.cmbtax = new System.Windows.Forms.ComboBox();
            this.txtfstate = new System.Windows.Forms.TextBox();
            this.Lblfstate = new System.Windows.Forms.Label();
            this.txttstate = new System.Windows.Forms.TextBox();
            this.lbltstate = new System.Windows.Forms.Label();
            this.pictureBox1 = new System.Windows.Forms.PictureBox();
            this.pictureBox2 = new System.Windows.Forms.PictureBox();
            this.LblState = new System.Windows.Forms.Label();
            this.Lblhelpstate = new System.Windows.Forms.Label();
            this.Lbltohelp = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox2)).BeginInit();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.DarkViolet;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 14.25F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Underline))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.White;
            this.label1.Location = new System.Drawing.Point(116, 8);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(133, 24);
            this.label1.TabIndex = 0;
            this.label1.Text = "GST- POPUP";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.DarkViolet;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.White;
            this.label2.Location = new System.Drawing.Point(57, 52);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(64, 13);
            this.label2.TabIndex = 2;
            this.label2.Text = "TaxType :";
            // 
            // cmbtax
            // 
            this.cmbtax.FormattingEnabled = true;
            this.cmbtax.Items.AddRange(new object[] {
            "Same State",
            "Other State",
            "Union Territory"});
            this.cmbtax.Location = new System.Drawing.Point(128, 50);
            this.cmbtax.Name = "cmbtax";
            this.cmbtax.Size = new System.Drawing.Size(139, 21);
            this.cmbtax.TabIndex = 3;
            this.cmbtax.SelectedIndexChanged += new System.EventHandler(this.cmbtax_SelectedIndexChanged);
            // 
            // txtfstate
            // 
            this.txtfstate.Location = new System.Drawing.Point(128, 76);
            this.txtfstate.Name = "txtfstate";
            this.txtfstate.Size = new System.Drawing.Size(139, 20);
            this.txtfstate.TabIndex = 7;
            this.txtfstate.Visible = false;
            this.txtfstate.DoubleClick += new System.EventHandler(this.txtfstate_DoubleClick);
            this.txtfstate.Enter += new System.EventHandler(this.txtfstate_Enter);
            this.txtfstate.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtfstate_KeyDown);
            this.txtfstate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtfstate_KeyPress);
            this.txtfstate.Leave += new System.EventHandler(this.txtfstate_Leave);
            // 
            // Lblfstate
            // 
            this.Lblfstate.AutoSize = true;
            this.Lblfstate.BackColor = System.Drawing.Color.DarkViolet;
            this.Lblfstate.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblfstate.ForeColor = System.Drawing.Color.White;
            this.Lblfstate.Location = new System.Drawing.Point(44, 77);
            this.Lblfstate.Name = "Lblfstate";
            this.Lblfstate.Size = new System.Drawing.Size(76, 13);
            this.Lblfstate.TabIndex = 6;
            this.Lblfstate.Text = "From State :";
            this.Lblfstate.Visible = false;
            // 
            // txttstate
            // 
            this.txttstate.Location = new System.Drawing.Point(128, 101);
            this.txttstate.Name = "txttstate";
            this.txttstate.Size = new System.Drawing.Size(139, 20);
            this.txttstate.TabIndex = 9;
            this.txttstate.Visible = false;
            this.txttstate.DoubleClick += new System.EventHandler(this.txttstate_DoubleClick);
            this.txttstate.Enter += new System.EventHandler(this.txttstate_Enter);
            this.txttstate.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txttstate_KeyDown);
            this.txttstate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txttstate_KeyPress);
            this.txttstate.Leave += new System.EventHandler(this.txttstate_Leave);
            // 
            // lbltstate
            // 
            this.lbltstate.AutoSize = true;
            this.lbltstate.BackColor = System.Drawing.Color.DarkViolet;
            this.lbltstate.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbltstate.ForeColor = System.Drawing.Color.White;
            this.lbltstate.Location = new System.Drawing.Point(56, 101);
            this.lbltstate.Name = "lbltstate";
            this.lbltstate.Size = new System.Drawing.Size(64, 13);
            this.lbltstate.TabIndex = 8;
            this.lbltstate.Text = "To State :";
            this.lbltstate.Visible = false;
            // 
            // pictureBox1
            // 
            this.pictureBox1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("pictureBox1.BackgroundImage")));
            this.pictureBox1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.pictureBox1.Location = new System.Drawing.Point(128, 148);
            this.pictureBox1.Name = "pictureBox1";
            this.pictureBox1.Size = new System.Drawing.Size(50, 37);
            this.pictureBox1.TabIndex = 10;
            this.pictureBox1.TabStop = false;
            this.pictureBox1.Click += new System.EventHandler(this.pictureBox1_Click);
            // 
            // pictureBox2
            // 
            this.pictureBox2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("pictureBox2.BackgroundImage")));
            this.pictureBox2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.pictureBox2.Location = new System.Drawing.Point(186, 148);
            this.pictureBox2.Name = "pictureBox2";
            this.pictureBox2.Size = new System.Drawing.Size(50, 37);
            this.pictureBox2.TabIndex = 11;
            this.pictureBox2.TabStop = false;
            this.pictureBox2.Click += new System.EventHandler(this.pictureBox2_Click);
            // 
            // LblState
            // 
            this.LblState.AutoSize = true;
            this.LblState.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblState.ForeColor = System.Drawing.Color.White;
            this.LblState.Location = new System.Drawing.Point(75, 77);
            this.LblState.Name = "LblState";
            this.LblState.Size = new System.Drawing.Size(45, 13);
            this.LblState.TabIndex = 12;
            this.LblState.Text = "State :";
            this.LblState.Visible = false;
            // 
            // Lblhelpstate
            // 
            this.Lblhelpstate.AutoSize = true;
            this.Lblhelpstate.ForeColor = System.Drawing.Color.White;
            this.Lblhelpstate.Location = new System.Drawing.Point(273, 79);
            this.Lblhelpstate.Name = "Lblhelpstate";
            this.Lblhelpstate.Size = new System.Drawing.Size(48, 13);
            this.Lblhelpstate.TabIndex = 13;
            this.Lblhelpstate.Text = "Press F1";
            this.Lblhelpstate.Visible = false;
            // 
            // Lbltohelp
            // 
            this.Lbltohelp.AutoSize = true;
            this.Lbltohelp.ForeColor = System.Drawing.Color.White;
            this.Lbltohelp.Location = new System.Drawing.Point(273, 107);
            this.Lbltohelp.Name = "Lbltohelp";
            this.Lbltohelp.Size = new System.Drawing.Size(48, 13);
            this.Lbltohelp.TabIndex = 14;
            this.Lbltohelp.Text = "Press F1";
            this.Lbltohelp.Visible = false;
            // 
            // FrmGSTPopUp
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.DarkViolet;
            this.ClientSize = new System.Drawing.Size(364, 206);
            this.Controls.Add(this.Lbltohelp);
            this.Controls.Add(this.Lblhelpstate);
            this.Controls.Add(this.LblState);
            this.Controls.Add(this.pictureBox2);
            this.Controls.Add(this.pictureBox1);
            this.Controls.Add(this.txttstate);
            this.Controls.Add(this.lbltstate);
            this.Controls.Add(this.txtfstate);
            this.Controls.Add(this.Lblfstate);
            this.Controls.Add(this.cmbtax);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
            this.Name = "FrmGSTPopUp";
            this.Text = "FrmGSTPopUp";
            this.Load += new System.EventHandler(this.FrmGSTPopUp_Load);
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox2)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox cmbtax;
        private System.Windows.Forms.TextBox txtfstate;
        private System.Windows.Forms.Label Lblfstate;
        private System.Windows.Forms.TextBox txttstate;
        private System.Windows.Forms.Label lbltstate;
        private System.Windows.Forms.PictureBox pictureBox1;
        private System.Windows.Forms.PictureBox pictureBox2;
        private System.Windows.Forms.Label LblState;
        private System.Windows.Forms.Label Lblhelpstate;
        private System.Windows.Forms.Label Lbltohelp;
    }
}