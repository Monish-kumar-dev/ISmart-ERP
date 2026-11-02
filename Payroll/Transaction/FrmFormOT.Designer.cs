namespace SWOT_MFG
{
    partial class FrmFormOT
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmFormOT));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.Btnprocess = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.FlxGrdOTForm = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtOTDate = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.label6 = new System.Windows.Forms.Label();
            this.FlxSRuleEngine = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdOTForm)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSRuleEngine)).BeginInit();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.Edit);
            this.tabControl1.Location = new System.Drawing.Point(2, 3);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(778, 491);
            this.tabControl1.TabIndex = 0;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.Controls.Add(this.Btnprocess);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.FlxGrdOTForm);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.TxtOTDate);
            this.Add.Controls.Add(this.label1);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(770, 463);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.UseVisualStyleBackColor = true;
            this.Add.Click += new System.EventHandler(this.Add_Click);
            // 
            // Btnprocess
            // 
            this.Btnprocess.BackColor = System.Drawing.Color.White;
            this.Btnprocess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnprocess.BackgroundImage")));
            this.Btnprocess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnprocess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnprocess.ForeColor = System.Drawing.Color.White;
            this.Btnprocess.Location = new System.Drawing.Point(454, 18);
            this.Btnprocess.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Btnprocess.Name = "Btnprocess";
            this.Btnprocess.Size = new System.Drawing.Size(100, 34);
            this.Btnprocess.TabIndex = 457;
            this.Btnprocess.Text = "&Process";
            this.Btnprocess.UseVisualStyleBackColor = false;
            this.Btnprocess.Click += new System.EventHandler(this.Btnprocess_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(376, 425);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 456;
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
            this.BtnSubmit.Location = new System.Drawing.Point(276, 425);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 455;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(536, 436);
            this.LblMandatory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 454;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // FlxGrdOTForm
            // 
            this.FlxGrdOTForm.ColumnInfo = resources.GetString("FlxGrdOTForm.ColumnInfo");
            this.FlxGrdOTForm.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdOTForm.Location = new System.Drawing.Point(10, 59);
            this.FlxGrdOTForm.Name = "FlxGrdOTForm";
            this.FlxGrdOTForm.Rows.Count = 2;
            this.FlxGrdOTForm.Rows.DefaultSize = 20;
            this.FlxGrdOTForm.Size = new System.Drawing.Size(753, 348);
            this.FlxGrdOTForm.StyleInfo = resources.GetString("FlxGrdOTForm.StyleInfo");
            this.FlxGrdOTForm.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxGrdOTForm.TabIndex = 453;
            this.FlxGrdOTForm.Tag = "";
            this.FlxGrdOTForm.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.System;
            this.FlxGrdOTForm.AfterEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxGrdOTForm_AfterEdit);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(418, 25);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 451;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // TxtOTDate
            // 
            this.TxtOTDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOTDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOTDate.Location = new System.Drawing.Point(340, 25);
            this.TxtOTDate.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtOTDate.MaxLength = 150;
            this.TxtOTDate.Name = "TxtOTDate";
            this.TxtOTDate.Size = new System.Drawing.Size(78, 21);
            this.TxtOTDate.TabIndex = 450;
            this.TxtOTDate.Tag = "D OT Date";
            this.TxtOTDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtOTDate_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(280, 28);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(58, 15);
            this.label1.TabIndex = 0;
            this.label1.Text = "OT Date :";
            // 
            // Edit
            // 
            this.Edit.Controls.Add(this.dateTimePicker1);
            this.Edit.Controls.Add(this.textBox1);
            this.Edit.Controls.Add(this.button1);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.label6);
            this.Edit.Controls.Add(this.FlxSRuleEngine);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(770, 463);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            this.Edit.UseVisualStyleBackColor = true;
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker1.Location = new System.Drawing.Point(348, 43);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(18, 21);
            this.dateTimePicker1.TabIndex = 460;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // textBox1
            // 
            this.textBox1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.textBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBox1.Location = new System.Drawing.Point(270, 43);
            this.textBox1.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.textBox1.MaxLength = 150;
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(78, 21);
            this.textBox1.TabIndex = 459;
            this.textBox1.Tag = "";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(396, 36);
            this.button1.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(97, 32);
            this.button1.TabIndex = 458;
            this.button1.Text = "&Process";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(531, 34);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(90, 34);
            this.BtnShowAll.TabIndex = 97;
            this.BtnShowAll.Text = "&Show All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(207, 45);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(58, 15);
            this.label6.TabIndex = 93;
            this.label6.Text = "OT Date :";
            // 
            // FlxSRuleEngine
            // 
            this.FlxSRuleEngine.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlxSRuleEngine.AllowEditing = false;
            this.FlxSRuleEngine.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.FlxSRuleEngine.AutoGenerateColumns = false;
            this.FlxSRuleEngine.ColumnInfo = resources.GetString("FlxSRuleEngine.ColumnInfo");
            this.FlxSRuleEngine.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxSRuleEngine.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxSRuleEngine.IgnoreDiacritics = true;
            this.FlxSRuleEngine.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlxSRuleEngine.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSRuleEngine.Location = new System.Drawing.Point(210, 83);
            this.FlxSRuleEngine.Name = "FlxSRuleEngine";
            this.FlxSRuleEngine.Rows.Count = 2;
            this.FlxSRuleEngine.Rows.DefaultSize = 20;
            this.FlxSRuleEngine.Size = new System.Drawing.Size(365, 352);
            this.FlxSRuleEngine.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxSRuleEngine.TabIndex = 92;
            this.FlxSRuleEngine.Tag = "";
            this.FlxSRuleEngine.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxSRuleEngine_MouseClick);
            // 
            // FrmFormOT
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(783, 494);
            this.Controls.Add(this.tabControl1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmFormOT";
            this.Text = "OT Form";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmFormOT_FormClosing);
            this.Load += new System.EventHandler(this.FrmFormOT_Load);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdOTForm)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSRuleEngine)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtOTDate;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdOTForm;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button Btnprocess;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label label6;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxSRuleEngine;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox textBox1;
    }
}