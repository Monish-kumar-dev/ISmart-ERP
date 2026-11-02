namespace SWOT_MFG
{
    partial class FrmCustomerGroup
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCustomerGroup));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.label5 = new System.Windows.Forms.Label();
            this.LblInsRow = new System.Windows.Forms.Label();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.label15 = new System.Windows.Forms.Label();
            this.label13 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.FlxGrdCustItemMap = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtCustGroupName = new System.Windows.Forms.TextBox();
            this.LblItem = new System.Windows.Forms.Label();
            this.TxtCustGroupCode = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.button1 = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            this.txtEdit = new System.Windows.Forms.TextBox();
            this.FlxEdit = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdCustItemMap)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxEdit)).BeginInit();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.Edit);
            this.tabControl1.Location = new System.Drawing.Point(5, 3);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(681, 458);
            this.tabControl1.TabIndex = 0;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.LblInsRow);
            this.Add.Controls.Add(this.LblDelRow);
            this.Add.Controls.Add(this.label15);
            this.Add.Controls.Add(this.label13);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.FlxGrdCustItemMap);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtCustGroupName);
            this.Add.Controls.Add(this.LblItem);
            this.Add.Controls.Add(this.TxtCustGroupCode);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(673, 430);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(61, 58);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(61, 15);
            this.label5.TabIndex = 87;
            this.label5.Text = "Press F1  ";
            this.label5.Visible = false;
            // 
            // LblInsRow
            // 
            this.LblInsRow.AutoSize = true;
            this.LblInsRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblInsRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsRow.Location = new System.Drawing.Point(254, 58);
            this.LblInsRow.Margin = new System.Windows.Forms.Padding(6, 0, 6, 0);
            this.LblInsRow.Name = "LblInsRow";
            this.LblInsRow.Size = new System.Drawing.Size(133, 15);
            this.LblInsRow.TabIndex = 86;
            this.LblInsRow.Text = "Press F3 To Insert Row";
            this.LblInsRow.Visible = false;
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(480, 58);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(139, 15);
            this.LblDelRow.TabIndex = 85;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            this.LblDelRow.Visible = false;
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.ForeColor = System.Drawing.Color.Blue;
            this.label15.Location = new System.Drawing.Point(659, 28);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(13, 15);
            this.label15.TabIndex = 84;
            this.label15.Text = "*";
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.ForeColor = System.Drawing.Color.Blue;
            this.label13.Location = new System.Drawing.Point(510, 404);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(109, 15);
            this.label13.TabIndex = 83;
            this.label13.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(267, 397);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(6, 3, 6, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 3;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(346, 397);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(6, 3, 6, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 4;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // FlxGrdCustItemMap
            // 
            this.FlxGrdCustItemMap.BackColor = System.Drawing.Color.LightGray;
            this.FlxGrdCustItemMap.ColumnInfo = resources.GetString("FlxGrdCustItemMap.ColumnInfo");
            this.FlxGrdCustItemMap.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdCustItemMap.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxGrdCustItemMap.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdCustItemMap.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdCustItemMap.Location = new System.Drawing.Point(46, 76);
            this.FlxGrdCustItemMap.Name = "FlxGrdCustItemMap";
            this.FlxGrdCustItemMap.Rows.Count = 2;
            this.FlxGrdCustItemMap.Rows.DefaultSize = 20;
            this.FlxGrdCustItemMap.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlxGrdCustItemMap.ShowCursor = true;
            this.FlxGrdCustItemMap.Size = new System.Drawing.Size(569, 317);
            this.FlxGrdCustItemMap.StyleInfo = resources.GetString("FlxGrdCustItemMap.StyleInfo");
            this.FlxGrdCustItemMap.TabIndex = 2;
            this.FlxGrdCustItemMap.Tag = "SS";
            this.FlxGrdCustItemMap.DoubleClick += new System.EventHandler(this.FlxGrdCustItemMap_DoubleClick);
            this.FlxGrdCustItemMap.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxGrdCustItemMap_KeyDown);
            this.FlxGrdCustItemMap.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxGrdCustItemMap_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(264, 27);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(140, 15);
            this.label1.TabIndex = 32;
            this.label1.Text = "Customer Group Name :";
            // 
            // TxtCustGroupName
            // 
            this.TxtCustGroupName.BackColor = System.Drawing.Color.White;
            this.TxtCustGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustGroupName.Location = new System.Drawing.Point(406, 25);
            this.TxtCustGroupName.MaxLength = 100;
            this.TxtCustGroupName.Name = "TxtCustGroupName";
            this.TxtCustGroupName.Size = new System.Drawing.Size(247, 21);
            this.TxtCustGroupName.TabIndex = 1;
            this.TxtCustGroupName.Tag = "S Customer Group Name";
            // 
            // LblItem
            // 
            this.LblItem.AutoSize = true;
            this.LblItem.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblItem.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItem.Location = new System.Drawing.Point(8, 25);
            this.LblItem.Name = "LblItem";
            this.LblItem.Size = new System.Drawing.Size(135, 15);
            this.LblItem.TabIndex = 30;
            this.LblItem.Text = "Customer Group Code :";
            // 
            // TxtCustGroupCode
            // 
            this.TxtCustGroupCode.BackColor = System.Drawing.Color.LightGray;
            this.TxtCustGroupCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustGroupCode.Enabled = false;
            this.TxtCustGroupCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustGroupCode.Location = new System.Drawing.Point(146, 24);
            this.TxtCustGroupCode.Name = "TxtCustGroupCode";
            this.TxtCustGroupCode.ReadOnly = true;
            this.TxtCustGroupCode.Size = new System.Drawing.Size(102, 21);
            this.TxtCustGroupCode.TabIndex = 29;
            this.TxtCustGroupCode.Tag = "";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.button1);
            this.Edit.Controls.Add(this.label2);
            this.Edit.Controls.Add(this.txtEdit);
            this.Edit.Controls.Add(this.FlxEdit);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(673, 430);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(461, 16);
            this.button1.Margin = new System.Windows.Forms.Padding(6, 3, 6, 3);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 33;
            this.button1.Text = "&Show All";
            this.button1.UseVisualStyleBackColor = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(112, 22);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(135, 15);
            this.label2.TabIndex = 32;
            this.label2.Text = "Customer Group Code :";
            // 
            // txtEdit
            // 
            this.txtEdit.BackColor = System.Drawing.Color.White;
            this.txtEdit.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtEdit.Location = new System.Drawing.Point(250, 21);
            this.txtEdit.Name = "txtEdit";
            this.txtEdit.Size = new System.Drawing.Size(171, 21);
            this.txtEdit.TabIndex = 31;
            this.txtEdit.Tag = "";
            this.txtEdit.TextChanged += new System.EventHandler(this.txtEdit_TextChanged);
            this.txtEdit.DoubleClick += new System.EventHandler(this.txtEdit_DoubleClick);
            this.txtEdit.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtEdit_KeyDown);
            this.txtEdit.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtEdit_KeyPress);
            // 
            // FlxEdit
            // 
            this.FlxEdit.BackColor = System.Drawing.Color.LightGray;
            this.FlxEdit.ColumnInfo = resources.GetString("FlxEdit.ColumnInfo");
            this.FlxEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxEdit.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxEdit.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxEdit.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxEdit.Location = new System.Drawing.Point(35, 64);
            this.FlxEdit.Name = "FlxEdit";
            this.FlxEdit.Rows.Count = 2;
            this.FlxEdit.Rows.DefaultSize = 20;
            this.FlxEdit.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlxEdit.ShowCursor = true;
            this.FlxEdit.Size = new System.Drawing.Size(608, 317);
            this.FlxEdit.StyleInfo = resources.GetString("FlxEdit.StyleInfo");
            this.FlxEdit.TabIndex = 3;
            this.FlxEdit.Tag = "SS";
            this.FlxEdit.Click += new System.EventHandler(this.FlxEdit_Click);
            this.FlxEdit.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxEdit_MouseClick);
            // 
            // FrmCustomerGroup
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(687, 463);
            this.Controls.Add(this.tabControl1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCustomerGroup";
            this.Tag = "Customer Group Master";
            this.Text = "Customer Group Master";
            this.Load += new System.EventHandler(this.FrmCustomerGroup_Load);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdCustItemMap)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxEdit)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtCustGroupName;
        private System.Windows.Forms.Label LblItem;
        private System.Windows.Forms.TextBox TxtCustGroupCode;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdCustItemMap;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.Label label15;
        private System.Windows.Forms.Label LblInsRow;
        private System.Windows.Forms.Label LblDelRow;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox txtEdit;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxEdit;
        private System.Windows.Forms.Button button1;
    }
}