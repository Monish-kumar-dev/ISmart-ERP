namespace SWOT_MFG
{
    partial class FrmDiscountStructure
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmDiscountStructure));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.BtnProcess = new C1.Win.C1Input.C1Button();
            this.TxtToDt = new System.Windows.Forms.DateTimePicker();
            this.TxtFromDt = new System.Windows.Forms.DateTimePicker();
            this.TransDt = new System.Windows.Forms.DateTimePicker();
            this.CmbState = new System.Windows.Forms.ComboBox();
            this.TxtDisNo = new System.Windows.Forms.TextBox();
            this.LblTransDt = new System.Windows.Forms.Label();
            this.LblToDt = new System.Windows.Forms.Label();
            this.LblFromDt = new System.Windows.Forms.Label();
            this.LblState = new System.Windows.Forms.Label();
            this.LblDiscountNo = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.c1ComboBox1 = new C1.Win.C1Input.C1ComboBox();
            this.FlxGrdDisCount = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TbDiscount = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.FlxGrdDealerList = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnCancel = new C1.Win.C1Input.C1Button();
            this.BtnSubmit = new C1.Win.C1Input.C1Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.TxtSDisNo = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnShowAll = new C1.Win.C1Input.C1Button();
            this.FlxGrdDiscountEdit = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.c1ComboBox1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdDisCount)).BeginInit();
            this.TbDiscount.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdDealerList)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdDiscountEdit)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.TxtToDt);
            this.groupBox1.Controls.Add(this.TxtFromDt);
            this.groupBox1.Controls.Add(this.TransDt);
            this.groupBox1.Controls.Add(this.CmbState);
            this.groupBox1.Controls.Add(this.TxtDisNo);
            this.groupBox1.Controls.Add(this.LblTransDt);
            this.groupBox1.Controls.Add(this.LblToDt);
            this.groupBox1.Controls.Add(this.LblFromDt);
            this.groupBox1.Controls.Add(this.LblState);
            this.groupBox1.Controls.Add(this.LblDiscountNo);
            this.groupBox1.Location = new System.Drawing.Point(5, -2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1246, 54);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Location = new System.Drawing.Point(180, 21);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.Size = new System.Drawing.Size(102, 21);
            this.TxtAccYear.TabIndex = 12;
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(1082, 15);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(105, 29);
            this.BtnProcess.TabIndex = 11;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // TxtToDt
            // 
            this.TxtToDt.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.TxtToDt.Location = new System.Drawing.Point(981, 18);
            this.TxtToDt.Name = "TxtToDt";
            this.TxtToDt.Size = new System.Drawing.Size(85, 21);
            this.TxtToDt.TabIndex = 9;
            this.TxtToDt.ValueChanged += new System.EventHandler(this.TxtToDt_ValueChanged);
            this.TxtToDt.Leave += new System.EventHandler(this.TxtToDt_Leave);
            // 
            // TxtFromDt
            // 
            this.TxtFromDt.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.TxtFromDt.Location = new System.Drawing.Point(813, 18);
            this.TxtFromDt.Name = "TxtFromDt";
            this.TxtFromDt.Size = new System.Drawing.Size(88, 21);
            this.TxtFromDt.TabIndex = 8;
            this.TxtFromDt.ValueChanged += new System.EventHandler(this.TxtFromDt_ValueChanged);
            this.TxtFromDt.Leave += new System.EventHandler(this.TxtFromDt_Leave);
            // 
            // TransDt
            // 
            this.TransDt.Enabled = false;
            this.TransDt.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.TransDt.Location = new System.Drawing.Point(379, 20);
            this.TransDt.Name = "TransDt";
            this.TransDt.Size = new System.Drawing.Size(88, 21);
            this.TransDt.TabIndex = 7;
            // 
            // CmbState
            // 
            this.CmbState.FormattingEnabled = true;
            this.CmbState.Location = new System.Drawing.Point(519, 18);
            this.CmbState.Name = "CmbState";
            this.CmbState.Size = new System.Drawing.Size(190, 23);
            this.CmbState.TabIndex = 6;
            // 
            // TxtDisNo
            // 
            this.TxtDisNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDisNo.Location = new System.Drawing.Point(110, 21);
            this.TxtDisNo.Name = "TxtDisNo";
            this.TxtDisNo.ReadOnly = true;
            this.TxtDisNo.Size = new System.Drawing.Size(71, 21);
            this.TxtDisNo.TabIndex = 5;
            // 
            // LblTransDt
            // 
            this.LblTransDt.AutoSize = true;
            this.LblTransDt.Location = new System.Drawing.Point(299, 22);
            this.LblTransDt.Name = "LblTransDt";
            this.LblTransDt.Size = new System.Drawing.Size(76, 15);
            this.LblTransDt.TabIndex = 4;
            this.LblTransDt.Text = "Trans. Date :";
            // 
            // LblToDt
            // 
            this.LblToDt.AutoSize = true;
            this.LblToDt.Location = new System.Drawing.Point(919, 21);
            this.LblToDt.Name = "LblToDt";
            this.LblToDt.Size = new System.Drawing.Size(56, 15);
            this.LblToDt.TabIndex = 3;
            this.LblToDt.Text = "To Date :";
            // 
            // LblFromDt
            // 
            this.LblFromDt.AutoSize = true;
            this.LblFromDt.Location = new System.Drawing.Point(738, 21);
            this.LblFromDt.Name = "LblFromDt";
            this.LblFromDt.Size = new System.Drawing.Size(71, 15);
            this.LblFromDt.TabIndex = 2;
            this.LblFromDt.Text = "From Date :";
            // 
            // LblState
            // 
            this.LblState.AutoSize = true;
            this.LblState.Location = new System.Drawing.Point(472, 21);
            this.LblState.Name = "LblState";
            this.LblState.Size = new System.Drawing.Size(41, 15);
            this.LblState.TabIndex = 1;
            this.LblState.Text = "State :";
            // 
            // LblDiscountNo
            // 
            this.LblDiscountNo.AutoSize = true;
            this.LblDiscountNo.Location = new System.Drawing.Point(5, 22);
            this.LblDiscountNo.Name = "LblDiscountNo";
            this.LblDiscountNo.Size = new System.Drawing.Size(102, 15);
            this.LblDiscountNo.TabIndex = 0;
            this.LblDiscountNo.Text = "Dis.Structure No :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.c1ComboBox1);
            this.groupBox2.Controls.Add(this.FlxGrdDisCount);
            this.groupBox2.Location = new System.Drawing.Point(5, 52);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1249, 172);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // c1ComboBox1
            // 
            this.c1ComboBox1.AutoOpen = false;
            this.c1ComboBox1.GapHeight = 0;
            this.c1ComboBox1.ImagePadding = new System.Windows.Forms.Padding(0);
            this.c1ComboBox1.Items.Add("Invoice");
            this.c1ComboBox1.Items.Add("Credit Note");
            this.c1ComboBox1.ItemsDisplayMember = "";
            this.c1ComboBox1.ItemsValueMember = "";
            this.c1ComboBox1.Location = new System.Drawing.Point(353, 109);
            this.c1ComboBox1.Name = "c1ComboBox1";
            this.c1ComboBox1.Size = new System.Drawing.Size(86, 19);
            this.c1ComboBox1.TabIndex = 2;
            this.c1ComboBox1.Tag = null;
            this.c1ComboBox1.Visible = false;
            this.c1ComboBox1.KeyDown += new System.Windows.Forms.KeyEventHandler(this.c1ComboBox1_KeyDown);
            // 
            // FlxGrdDisCount
            // 
            this.FlxGrdDisCount.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxGrdDisCount.ColumnInfo = resources.GetString("FlxGrdDisCount.ColumnInfo");
            this.FlxGrdDisCount.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdDisCount.Location = new System.Drawing.Point(7, 15);
            this.FlxGrdDisCount.Name = "FlxGrdDisCount";
            this.FlxGrdDisCount.Rows.Count = 1;
            this.FlxGrdDisCount.Rows.DefaultSize = 20;
            this.FlxGrdDisCount.Size = new System.Drawing.Size(1234, 150);
            this.FlxGrdDisCount.StyleInfo = resources.GetString("FlxGrdDisCount.StyleInfo");
            this.FlxGrdDisCount.TabIndex = 0;
            this.FlxGrdDisCount.SetupEditor += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxGrdDisCount_SetupEditor);
            this.FlxGrdDisCount.DoubleClick += new System.EventHandler(this.FlxGrdDisCount_DoubleClick);
            this.FlxGrdDisCount.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxGrdDisCount_KeyDown);
            // 
            // TbDiscount
            // 
            this.TbDiscount.Controls.Add(this.Add);
            this.TbDiscount.Controls.Add(this.Edit);
            this.TbDiscount.Location = new System.Drawing.Point(-1, -2);
            this.TbDiscount.Name = "TbDiscount";
            this.TbDiscount.SelectedIndex = 0;
            this.TbDiscount.Size = new System.Drawing.Size(1266, 582);
            this.TbDiscount.TabIndex = 2;
            this.TbDiscount.SelectedIndexChanged += new System.EventHandler(this.TbDiscount_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.Controls.Add(this.groupBox3);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Controls.Add(this.groupBox2);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1258, 554);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.UseVisualStyleBackColor = true;
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.FlxGrdDealerList);
            this.groupBox3.Location = new System.Drawing.Point(5, 224);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(1249, 283);
            this.groupBox3.TabIndex = 12;
            this.groupBox3.TabStop = false;
            // 
            // FlxGrdDealerList
            // 
            this.FlxGrdDealerList.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxGrdDealerList.ColumnInfo = resources.GetString("FlxGrdDealerList.ColumnInfo");
            this.FlxGrdDealerList.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdDealerList.Location = new System.Drawing.Point(7, 14);
            this.FlxGrdDealerList.Name = "FlxGrdDealerList";
            this.FlxGrdDealerList.Rows.DefaultSize = 20;
            this.FlxGrdDealerList.Size = new System.Drawing.Size(1234, 263);
            this.FlxGrdDealerList.StyleInfo = resources.GetString("FlxGrdDealerList.StyleInfo");
            this.FlxGrdDealerList.TabIndex = 1;
            // 
            // BtnCancel
            // 
            this.BtnCancel.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnCancel.Location = new System.Drawing.Point(632, 516);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(105, 29);
            this.BtnCancel.TabIndex = 11;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = true;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnSubmit.Location = new System.Drawing.Point(521, 516);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(105, 29);
            this.BtnSubmit.TabIndex = 10;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // Edit
            // 
            this.Edit.Controls.Add(this.TxtSDisNo);
            this.Edit.Controls.Add(this.label1);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.FlxGrdDiscountEdit);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1258, 554);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            this.Edit.UseVisualStyleBackColor = true;
            // 
            // TxtSDisNo
            // 
            this.TxtSDisNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSDisNo.Location = new System.Drawing.Point(217, 19);
            this.TxtSDisNo.Name = "TxtSDisNo";
            this.TxtSDisNo.Size = new System.Drawing.Size(259, 21);
            this.TxtSDisNo.TabIndex = 88;
            this.TxtSDisNo.TextChanged += new System.EventHandler(this.TxtSDisNo_TextChanged);
            this.TxtSDisNo.DoubleClick += new System.EventHandler(this.TxtSDisNo_DoubleClick);
            this.TxtSDisNo.Enter += new System.EventHandler(this.TxtSDisNo_Enter);
            this.TxtSDisNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSDisNo_KeyDown);
            this.TxtSDisNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSDisNo_KeyPress);
            this.TxtSDisNo.Leave += new System.EventHandler(this.TxtSDisNo_Leave);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(111, 21);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(102, 15);
            this.label1.TabIndex = 87;
            this.label1.Text = "Dis.Structure No :";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnShowAll.Location = new System.Drawing.Point(950, 19);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(105, 29);
            this.BtnShowAll.TabIndex = 86;
            this.BtnShowAll.Text = "&ShowAll";
            this.BtnShowAll.UseVisualStyleBackColor = true;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FlxGrdDiscountEdit
            // 
            this.FlxGrdDiscountEdit.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlxGrdDiscountEdit.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxGrdDiscountEdit.ColumnInfo = resources.GetString("FlxGrdDiscountEdit.ColumnInfo");
            this.FlxGrdDiscountEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdDiscountEdit.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdDiscountEdit.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdDiscountEdit.Location = new System.Drawing.Point(51, 54);
            this.FlxGrdDiscountEdit.Name = "FlxGrdDiscountEdit";
            this.FlxGrdDiscountEdit.Rows.Count = 2;
            this.FlxGrdDiscountEdit.Rows.DefaultSize = 20;
            this.FlxGrdDiscountEdit.Size = new System.Drawing.Size(1156, 491);
            this.FlxGrdDiscountEdit.StyleInfo = resources.GetString("FlxGrdDiscountEdit.StyleInfo");
            this.FlxGrdDiscountEdit.TabIndex = 85;
            this.FlxGrdDiscountEdit.TabStop = false;
            this.FlxGrdDiscountEdit.Click += new System.EventHandler(this.FlxGrdDiscountEdit_Click);
            // 
            // FrmDiscountStructure
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.White;
            this.ClientSize = new System.Drawing.Size(1263, 579);
            this.Controls.Add(this.TbDiscount);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmDiscountStructure";
            this.Text = "Discount Structure";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmDiscountStructure_FormClosing);
            this.Load += new System.EventHandler(this.FrmDiscountStructure_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.c1ComboBox1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdDisCount)).EndInit();
            this.TbDiscount.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdDealerList)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdDiscountEdit)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private C1.Win.C1Input.C1Button BtnProcess;
        private System.Windows.Forms.DateTimePicker TxtToDt;
        private System.Windows.Forms.DateTimePicker TxtFromDt;
        private System.Windows.Forms.DateTimePicker TransDt;
        private System.Windows.Forms.ComboBox CmbState;
        private System.Windows.Forms.TextBox TxtDisNo;
        private System.Windows.Forms.Label LblTransDt;
        private System.Windows.Forms.Label LblToDt;
        private System.Windows.Forms.Label LblFromDt;
        private System.Windows.Forms.Label LblState;
        private System.Windows.Forms.Label LblDiscountNo;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.TabControl TbDiscount;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.GroupBox groupBox3;
        private C1.Win.C1Input.C1Button BtnCancel;
        private C1.Win.C1Input.C1Button BtnSubmit;
        private System.Windows.Forms.TabPage Edit;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdDiscountEdit;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdDisCount;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdDealerList;
        private System.Windows.Forms.TextBox TxtAccYear;
        private C1.Win.C1Input.C1Button BtnShowAll;
        private C1.Win.C1Input.C1ComboBox c1ComboBox1;
        private System.Windows.Forms.TextBox TxtSDisNo;
        private System.Windows.Forms.Label label1;
    }
}