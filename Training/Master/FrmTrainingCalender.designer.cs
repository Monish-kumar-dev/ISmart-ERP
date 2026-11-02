namespace SWOT_MFG
{
    partial class FrmTrainingCalender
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTrainingCalender));
            this.TbCtrlMainSch = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.DTPs = new System.Windows.Forms.DateTimePicker();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label13 = new System.Windows.Forms.Label();
            this.TxtMainCategory = new System.Windows.Forms.TextBox();
            this.label11 = new System.Windows.Forms.Label();
            this.LblRowInsert = new System.Windows.Forms.Label();
            this.lblrow = new System.Windows.Forms.Label();
            this.FlxMainSchedule = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.label7 = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.TxtDummyNo = new System.Windows.Forms.TextBox();
            this.LblSHelp2 = new System.Windows.Forms.Label();
            this.SFlxGrdMainSch = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtSEntry = new System.Windows.Forms.TextBox();
            this.BtnGet = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TbCtrlMainSch.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxMainSchedule)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.SFlxGrdMainSch)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlMainSch
            // 
            this.TbCtrlMainSch.Controls.Add(this.Add);
            this.TbCtrlMainSch.Controls.Add(this.Edit);
            this.TbCtrlMainSch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlMainSch.Location = new System.Drawing.Point(1, 3);
            this.TbCtrlMainSch.Name = "TbCtrlMainSch";
            this.TbCtrlMainSch.SelectedIndex = 0;
            this.TbCtrlMainSch.Size = new System.Drawing.Size(1184, 554);
            this.TbCtrlMainSch.TabIndex = 32;
            this.TbCtrlMainSch.SelectedIndexChanged += new System.EventHandler(this.TbCtrlMainSch_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.DTPs);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.label13);
            this.Add.Controls.Add(this.TxtMainCategory);
            this.Add.Controls.Add(this.label11);
            this.Add.Controls.Add(this.LblRowInsert);
            this.Add.Controls.Add(this.lblrow);
            this.Add.Controls.Add(this.FlxMainSchedule);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.label7);
            this.Add.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1176, 526);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.Click += new System.EventHandler(this.Add_Click);
            // 
            // DTPs
            // 
            this.DTPs.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTPs.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTPs.Location = new System.Drawing.Point(709, 12);
            this.DTPs.Margin = new System.Windows.Forms.Padding(3, 5, 3, 5);
            this.DTPs.MaxDate = new System.DateTime(2018, 4, 1, 0, 0, 0, 0);
            this.DTPs.MinDate = new System.DateTime(2016, 12, 31, 0, 0, 0, 0);
            this.DTPs.Name = "DTPs";
            this.DTPs.Size = new System.Drawing.Size(19, 21);
            this.DTPs.TabIndex = 389;
            this.DTPs.Value = new System.DateTime(2017, 5, 16, 0, 0, 0, 0);
            this.DTPs.Visible = false;
            this.DTPs.ValueChanged += new System.EventHandler(this.DTPs_ValueChanged);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(888, 20);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 385;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click_1);
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.ForeColor = System.Drawing.Color.Blue;
            this.label13.Location = new System.Drawing.Point(337, 22);
            this.label13.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(12, 15);
            this.label13.TabIndex = 84;
            this.label13.Text = "*";
            // 
            // TxtMainCategory
            // 
            this.TxtMainCategory.BackColor = System.Drawing.Color.White;
            this.TxtMainCategory.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMainCategory.Location = new System.Drawing.Point(144, 19);
            this.TxtMainCategory.Name = "TxtMainCategory";
            this.TxtMainCategory.Size = new System.Drawing.Size(189, 21);
            this.TxtMainCategory.TabIndex = 1;
            this.TxtMainCategory.Tag = "";
            this.TxtMainCategory.TextChanged += new System.EventHandler(this.TxtMainCategory_TextChanged);
            this.TxtMainCategory.DoubleClick += new System.EventHandler(this.TxtMainCategory_DoubleClick);
            this.TxtMainCategory.Enter += new System.EventHandler(this.TxtMainCategory_Enter);
            this.TxtMainCategory.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMainCategory_KeyDown);
            this.TxtMainCategory.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMainCategory_KeyPress);
            this.TxtMainCategory.Leave += new System.EventHandler(this.TxtMainCategory_Leave);
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.Location = new System.Drawing.Point(101, 21);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(38, 15);
            this.label11.TabIndex = 81;
            this.label11.Text = "Year :";
            // 
            // LblRowInsert
            // 
            this.LblRowInsert.AutoSize = true;
            this.LblRowInsert.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowInsert.ForeColor = System.Drawing.Color.Blue;
            this.LblRowInsert.Location = new System.Drawing.Point(146, 58);
            this.LblRowInsert.Name = "LblRowInsert";
            this.LblRowInsert.Size = new System.Drawing.Size(133, 15);
            this.LblRowInsert.TabIndex = 77;
            this.LblRowInsert.Text = "Press F3 To Insert Row";
            this.LblRowInsert.Visible = false;
            // 
            // lblrow
            // 
            this.lblrow.AutoSize = true;
            this.lblrow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrow.ForeColor = System.Drawing.Color.Blue;
            this.lblrow.Location = new System.Drawing.Point(865, 57);
            this.lblrow.Name = "lblrow";
            this.lblrow.Size = new System.Drawing.Size(139, 15);
            this.lblrow.TabIndex = 78;
            this.lblrow.Text = "Press F2 To Delete Row";
            this.lblrow.Visible = false;
            // 
            // FlxMainSchedule
            // 
            this.FlxMainSchedule.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlxMainSchedule.ColumnInfo = resources.GetString("FlxMainSchedule.ColumnInfo");
            this.FlxMainSchedule.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxMainSchedule.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxMainSchedule.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxMainSchedule.Location = new System.Drawing.Point(6, 83);
            this.FlxMainSchedule.Name = "FlxMainSchedule";
            this.FlxMainSchedule.Rows.Count = 2;
            this.FlxMainSchedule.Rows.DefaultSize = 20;
            this.FlxMainSchedule.Size = new System.Drawing.Size(1157, 378);
            this.FlxMainSchedule.StyleInfo = resources.GetString("FlxMainSchedule.StyleInfo");
            this.FlxMainSchedule.TabIndex = 3;
            this.FlxMainSchedule.TabStop = false;
            this.FlxMainSchedule.Tag = "";
            this.FlxMainSchedule.LeaveCell += new System.EventHandler(this.FlxMainSchedule_LeaveCell);
            this.FlxMainSchedule.AfterEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxMainSchedule_AfterEdit);
            this.FlxMainSchedule.SetupEditor += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxMainSchedule_SetupEditor);
            this.FlxMainSchedule.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxMainSchedule_KeyDown);
            this.FlxMainSchedule.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxMainSchedule_KeyPress);
            this.FlxMainSchedule.Validated += new System.EventHandler(this.FlxMainSchedule_Validated);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(599, 475);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 5;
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
            this.BtnSubmit.Location = new System.Drawing.Point(516, 475);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 4;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(1033, 503);
            this.label7.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(109, 15);
            this.label7.TabIndex = 33;
            this.label7.Text = "* Mandatory Fields";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.TxtDummyNo);
            this.Edit.Controls.Add(this.LblSHelp2);
            this.Edit.Controls.Add(this.SFlxGrdMainSch);
            this.Edit.Controls.Add(this.label8);
            this.Edit.Controls.Add(this.TxtSEntry);
            this.Edit.Controls.Add(this.BtnGet);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1176, 526);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // TxtDummyNo
            // 
            this.TxtDummyNo.Location = new System.Drawing.Point(907, 474);
            this.TxtDummyNo.Name = "TxtDummyNo";
            this.TxtDummyNo.Size = new System.Drawing.Size(100, 21);
            this.TxtDummyNo.TabIndex = 55;
            this.TxtDummyNo.Visible = false;
            // 
            // LblSHelp2
            // 
            this.LblSHelp2.AutoSize = true;
            this.LblSHelp2.BackColor = System.Drawing.Color.Transparent;
            this.LblSHelp2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSHelp2.ForeColor = System.Drawing.Color.Blue;
            this.LblSHelp2.Location = new System.Drawing.Point(552, 43);
            this.LblSHelp2.Name = "LblSHelp2";
            this.LblSHelp2.Size = new System.Drawing.Size(56, 15);
            this.LblSHelp2.TabIndex = 54;
            this.LblSHelp2.Text = "Press F1 ";
            this.LblSHelp2.Visible = false;
            // 
            // SFlxGrdMainSch
            // 
            this.SFlxGrdMainSch.AllowDelete = true;
            this.SFlxGrdMainSch.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.SFlxGrdMainSch.AllowEditing = false;
            this.SFlxGrdMainSch.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.SFlxGrdMainSch.ColumnInfo = resources.GetString("SFlxGrdMainSch.ColumnInfo");
            this.SFlxGrdMainSch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.SFlxGrdMainSch.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.SFlxGrdMainSch.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.SFlxGrdMainSch.Location = new System.Drawing.Point(315, 82);
            this.SFlxGrdMainSch.Name = "SFlxGrdMainSch";
            this.SFlxGrdMainSch.Rows.Count = 2;
            this.SFlxGrdMainSch.Rows.DefaultSize = 20;
            this.SFlxGrdMainSch.Size = new System.Drawing.Size(586, 395);
            this.SFlxGrdMainSch.StyleInfo = resources.GetString("SFlxGrdMainSch.StyleInfo");
            this.SFlxGrdMainSch.TabIndex = 50;
            this.SFlxGrdMainSch.TabStop = false;
            this.SFlxGrdMainSch.MouseClick += new System.Windows.Forms.MouseEventHandler(this.SFlxGrdMainSch_MouseClick);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(392, 41);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(38, 15);
            this.label8.TabIndex = 47;
            this.label8.Text = "Year :";
            // 
            // TxtSEntry
            // 
            this.TxtSEntry.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEntry.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntry.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSEntry.Location = new System.Drawing.Point(436, 39);
            this.TxtSEntry.MaxLength = 100;
            this.TxtSEntry.Name = "TxtSEntry";
            this.TxtSEntry.Size = new System.Drawing.Size(110, 21);
            this.TxtSEntry.TabIndex = 42;
            this.TxtSEntry.Tag = "";
            this.TxtSEntry.DoubleClick += new System.EventHandler(this.TxtSEntry_DoubleClick);
            this.TxtSEntry.Enter += new System.EventHandler(this.TxtSEntry_Enter);
            this.TxtSEntry.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEntry_KeyDown);
            this.TxtSEntry.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEntry_KeyPress);
            this.TxtSEntry.Leave += new System.EventHandler(this.TxtSEntry_Leave);
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(745, 33);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 48;
            this.BtnGet.Text = "Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(826, 33);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 49;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmTrainingCalender
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1185, 558);
            this.Controls.Add(this.TbCtrlMainSch);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTrainingCalender";
            this.Text = "Training Calender of the Year";
            this.Load += new System.EventHandler(this.FrmMaintenanceSch_Load);
            this.TbCtrlMainSch.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxMainSchedule)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.SFlxGrdMainSch)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlMainSch;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblSHelp2;
        private System.Windows.Forms.Button BtnGet;
        private C1.Win.C1FlexGrid.C1FlexGrid SFlxGrdMainSch;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox TxtSEntry;
        private System.Windows.Forms.TextBox TxtDummyNo;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.DateTimePicker DTPs;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.TextBox TxtMainCategory;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.Label LblRowInsert;
        private System.Windows.Forms.Label lblrow;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxMainSchedule;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label label7;

    }
}