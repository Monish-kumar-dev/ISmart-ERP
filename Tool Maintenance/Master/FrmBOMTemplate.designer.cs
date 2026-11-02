namespace SWOT_MFG
{
    partial class FrmBOMTemplate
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBOMTemplate));
            this.TblBomTemplate = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.lbls1 = new System.Windows.Forms.Label();
            this.lblhelp1 = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.FlxToolBOM = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.lblRowIns = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.lblrowDelete = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.txtTempName = new System.Windows.Forms.TextBox();
            this.TxtTempNo = new System.Windows.Forms.TextBox();
            this.btCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.ToolBomEdit = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtSWoNo = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.TblBomTemplate.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxToolBOM)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.ToolBomEdit)).BeginInit();
            this.SuspendLayout();
            // 
            // TblBomTemplate
            // 
            this.TblBomTemplate.Controls.Add(this.Add);
            this.TblBomTemplate.Controls.Add(this.Edit);
            this.TblBomTemplate.Location = new System.Drawing.Point(-2, 2);
            this.TblBomTemplate.Name = "TblBomTemplate";
            this.TblBomTemplate.SelectedIndex = 0;
            this.TblBomTemplate.Size = new System.Drawing.Size(911, 472);
            this.TblBomTemplate.TabIndex = 0;
            this.TblBomTemplate.SelectedIndexChanged += new System.EventHandler(this.TblBomTemplate_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.lbls1);
            this.Add.Controls.Add(this.lblhelp1);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Controls.Add(this.lblRowIns);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.lblrowDelete);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.txtTempName);
            this.Add.Controls.Add(this.TxtTempNo);
            this.Add.Controls.Add(this.btCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(903, 446);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // lbls1
            // 
            this.lbls1.AutoSize = true;
            this.lbls1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lbls1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls1.ForeColor = System.Drawing.Color.Blue;
            this.lbls1.Location = new System.Drawing.Point(821, 19);
            this.lbls1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lbls1.Name = "lbls1";
            this.lbls1.Size = new System.Drawing.Size(13, 15);
            this.lbls1.TabIndex = 84;
            this.lbls1.Text = "*";
            // 
            // lblhelp1
            // 
            this.lblhelp1.AutoSize = true;
            this.lblhelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp1.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp1.Location = new System.Drawing.Point(415, 54);
            this.lblhelp1.Name = "lblhelp1";
            this.lblhelp1.Size = new System.Drawing.Size(55, 15);
            this.lblhelp1.TabIndex = 81;
            this.lblhelp1.Text = "Press F1";
            this.lblhelp1.Visible = false;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.FlxToolBOM);
            this.groupBox1.Location = new System.Drawing.Point(2, 72);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(898, 308);
            this.groupBox1.TabIndex = 67;
            this.groupBox1.TabStop = false;
            // 
            // FlxToolBOM
            // 
            this.FlxToolBOM.ColumnInfo = resources.GetString("FlxToolBOM.ColumnInfo");
            this.FlxToolBOM.Font = new System.Drawing.Font("Calibri", 9.75F);
            this.FlxToolBOM.Location = new System.Drawing.Point(6, 22);
            this.FlxToolBOM.Name = "FlxToolBOM";
            this.FlxToolBOM.Rows.Count = 2;
            this.FlxToolBOM.Rows.DefaultSize = 22;
            this.FlxToolBOM.Size = new System.Drawing.Size(886, 273);
            this.FlxToolBOM.StyleInfo = resources.GetString("FlxToolBOM.StyleInfo");
            this.FlxToolBOM.TabIndex = 0;
            this.FlxToolBOM.Tag = "SOOOOOOOONOOOO";
            this.FlxToolBOM.Enter += new System.EventHandler(this.FlxToolBOM_Enter);
            this.FlxToolBOM.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxToolBOM_KeyDown);
            this.FlxToolBOM.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxToolBOM_KeyPress);
            this.FlxToolBOM.Leave += new System.EventHandler(this.FlxToolBOM_Leave);
            this.FlxToolBOM.MouseDoubleClick += new System.Windows.Forms.MouseEventHandler(this.FlxToolBOM_MouseDoubleClick);
            // 
            // lblRowIns
            // 
            this.lblRowIns.AutoSize = true;
            this.lblRowIns.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblRowIns.ForeColor = System.Drawing.Color.Blue;
            this.lblRowIns.Location = new System.Drawing.Point(683, 54);
            this.lblRowIns.Name = "lblRowIns";
            this.lblRowIns.Size = new System.Drawing.Size(133, 15);
            this.lblRowIns.TabIndex = 83;
            this.lblRowIns.Text = "Press F3 To Insert Row";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(390, 19);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(96, 15);
            this.label2.TabIndex = 66;
            this.label2.Text = "Template Name :";
            // 
            // lblrowDelete
            // 
            this.lblrowDelete.AutoSize = true;
            this.lblrowDelete.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrowDelete.ForeColor = System.Drawing.Color.Blue;
            this.lblrowDelete.Location = new System.Drawing.Point(67, 52);
            this.lblrowDelete.Name = "lblrowDelete";
            this.lblrowDelete.Size = new System.Drawing.Size(139, 15);
            this.lblrowDelete.TabIndex = 82;
            this.lblrowDelete.Text = "Press F2 To Delete Row";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(67, 19);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(80, 15);
            this.label1.TabIndex = 65;
            this.label1.Text = "Template No :";
            // 
            // txtTempName
            // 
            this.txtTempName.BackColor = System.Drawing.Color.White;
            this.txtTempName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtTempName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtTempName.Location = new System.Drawing.Point(492, 17);
            this.txtTempName.Name = "txtTempName";
            this.txtTempName.Size = new System.Drawing.Size(322, 23);
            this.txtTempName.TabIndex = 11;
            this.txtTempName.Tag = "";
            // 
            // TxtTempNo
            // 
            this.TxtTempNo.BackColor = System.Drawing.Color.White;
            this.TxtTempNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTempNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTempNo.Location = new System.Drawing.Point(153, 17);
            this.TxtTempNo.Name = "TxtTempNo";
            this.TxtTempNo.ReadOnly = true;
            this.TxtTempNo.Size = new System.Drawing.Size(150, 23);
            this.TxtTempNo.TabIndex = 10;
            this.TxtTempNo.Tag = "";
            // 
            // btCancel
            // 
            this.btCancel.BackColor = System.Drawing.Color.White;
            this.btCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btCancel.BackgroundImage")));
            this.btCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btCancel.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btCancel.ForeColor = System.Drawing.Color.White;
            this.btCancel.Location = new System.Drawing.Point(452, 399);
            this.btCancel.Name = "btCancel";
            this.btCancel.Size = new System.Drawing.Size(100, 34);
            this.btCancel.TabIndex = 9;
            this.btCancel.Text = "&Cancel";
            this.btCancel.UseVisualStyleBackColor = false;
            this.btCancel.Click += new System.EventHandler(this.btCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(350, 398);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 8;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.button1);
            this.Edit.Controls.Add(this.ToolBomEdit);
            this.Edit.Controls.Add(this.label6);
            this.Edit.Controls.Add(this.TxtSWoNo);
            this.Edit.Controls.Add(this.label7);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(903, 446);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(796, 18);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 6678;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(716, 18);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 6677;
            this.button1.Text = "&Get";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click_1);
            // 
            // ToolBomEdit
            // 
            this.ToolBomEdit.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.ToolBomEdit.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.ToolBomEdit.ColumnInfo = resources.GetString("ToolBomEdit.ColumnInfo");
            this.ToolBomEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.ToolBomEdit.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.ToolBomEdit.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.ToolBomEdit.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.ToolBomEdit.Location = new System.Drawing.Point(89, 69);
            this.ToolBomEdit.Name = "ToolBomEdit";
            this.ToolBomEdit.Rows.Count = 2;
            this.ToolBomEdit.Rows.DefaultSize = 20;
            this.ToolBomEdit.Size = new System.Drawing.Size(724, 352);
            this.ToolBomEdit.StyleInfo = resources.GetString("ToolBomEdit.StyleInfo");
            this.ToolBomEdit.TabIndex = 6676;
            this.ToolBomEdit.TabStop = false;
            this.ToolBomEdit.MouseClick += new System.Windows.Forms.MouseEventHandler(this.ToolBomEdit_MouseClick_1);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(608, 25);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(45, 13);
            this.label6.TabIndex = 6675;
            this.label6.Text = "PressF1";
            this.label6.Visible = false;
            // 
            // TxtSWoNo
            // 
            this.TxtSWoNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSWoNo.Location = new System.Drawing.Point(337, 21);
            this.TxtSWoNo.Name = "TxtSWoNo";
            this.TxtSWoNo.Size = new System.Drawing.Size(266, 20);
            this.TxtSWoNo.TabIndex = 6674;
            this.TxtSWoNo.DoubleClick += new System.EventHandler(this.TxtSWoNo_DoubleClick_1);
            this.TxtSWoNo.Enter += new System.EventHandler(this.TxtSWoNo_Enter_1);
            this.TxtSWoNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSWoNo_KeyDown_1);
            this.TxtSWoNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSWoNo_KeyPress_1);
            this.TxtSWoNo.Leave += new System.EventHandler(this.TxtSWoNo_Leave_1);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(249, 24);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(82, 14);
            this.label7.TabIndex = 6673;
            this.label7.Text = "Template No :";
            // 
            // FrmBOMTemplate
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(909, 475);
            this.Controls.Add(this.TblBomTemplate);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmBOMTemplate";
            this.Text = "BOM Template";
            this.Load += new System.EventHandler(this.FrmBOMTemplate_Load);
            this.TblBomTemplate.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxToolBOM)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.ToolBomEdit)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TblBomTemplate;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button btCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox txtTempName;
        private System.Windows.Forms.TextBox TxtTempNo;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.GroupBox groupBox1;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxToolBOM;
        private System.Windows.Forms.Label lblhelp1;
        private System.Windows.Forms.Label lblRowIns;
        private System.Windows.Forms.Label lblrowDelete;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Button button1;
        private C1.Win.C1FlexGrid.C1FlexGrid ToolBomEdit;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtSWoNo;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label lbls1;
    }
}