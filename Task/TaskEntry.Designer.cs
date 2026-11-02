namespace SWOT_MFG
{
    partial class TaskEntry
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(TaskEntry));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.txtEntryNo = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.txtEntryDate = new System.Windows.Forms.TextBox();
            this.dtp = new System.Windows.Forms.DateTimePicker();
            this.FlxTaskEntry = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.tbTaskEntry = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblRevDate = new System.Windows.Forms.Label();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.txtRevDate = new System.Windows.Forms.TextBox();
            this.LblRevisionNo = new System.Windows.Forms.Label();
            this.txtRevNo = new System.Windows.Forms.TextBox();
            this.ChkRevisionNo = new System.Windows.Forms.CheckBox();
            this.txtAccountYear = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.cmbTaskType = new System.Windows.Forms.ComboBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.Btnsubmit = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.TaskEntryEdit = new SWOT_MFG.DataGridViewEx();
            this.LeaveRequestNio = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveRequestDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.txtSTaskEntry = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.EntryNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EntryDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.FlxTaskEntry)).BeginInit();
            this.tbTaskEntry.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.TaskEntryEdit)).BeginInit();
            this.SuspendLayout();
            // 
            // txtEntryNo
            // 
            this.txtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtEntryNo.Location = new System.Drawing.Point(138, 14);
            this.txtEntryNo.Name = "txtEntryNo";
            this.txtEntryNo.Size = new System.Drawing.Size(94, 22);
            this.txtEntryNo.TabIndex = 0;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(71, 15);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(65, 16);
            this.label1.TabIndex = 1;
            this.label1.Text = "EntryNo :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(382, 15);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(81, 16);
            this.label2.TabIndex = 2;
            this.label2.Text = "Entry Date :";
            // 
            // txtEntryDate
            // 
            this.txtEntryDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtEntryDate.Location = new System.Drawing.Point(465, 13);
            this.txtEntryDate.Name = "txtEntryDate";
            this.txtEntryDate.Size = new System.Drawing.Size(119, 22);
            this.txtEntryDate.TabIndex = 3;
            // 
            // dtp
            // 
            this.dtp.Location = new System.Drawing.Point(579, 13);
            this.dtp.Name = "dtp";
            this.dtp.Size = new System.Drawing.Size(20, 22);
            this.dtp.TabIndex = 4;
            // 
            // FlxTaskEntry
            // 
            this.FlxTaskEntry.ColumnInfo = resources.GetString("FlxTaskEntry.ColumnInfo");
            this.FlxTaskEntry.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.FlxTaskEntry.Location = new System.Drawing.Point(6, 79);
            this.FlxTaskEntry.Name = "FlxTaskEntry";
            this.FlxTaskEntry.Rows.Count = 2;
            this.FlxTaskEntry.Rows.DefaultSize = 25;
            this.FlxTaskEntry.Size = new System.Drawing.Size(1043, 313);
            this.FlxTaskEntry.StyleInfo = resources.GetString("FlxTaskEntry.StyleInfo");
            this.FlxTaskEntry.TabIndex = 5;
            this.FlxTaskEntry.Tag = "SOSOOOOOOOOOOOOOOOOOOOOO";
            this.FlxTaskEntry.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxTaskEntry_KeyDown);
            this.FlxTaskEntry.MouseDoubleClick += new System.Windows.Forms.MouseEventHandler(this.FlxTaskEntry_MouseDoubleClick);
            // 
            // tbTaskEntry
            // 
            this.tbTaskEntry.Controls.Add(this.Add);
            this.tbTaskEntry.Controls.Add(this.Edit);
            this.tbTaskEntry.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbTaskEntry.Location = new System.Drawing.Point(2, 0);
            this.tbTaskEntry.Name = "tbTaskEntry";
            this.tbTaskEntry.SelectedIndex = 0;
            this.tbTaskEntry.Size = new System.Drawing.Size(1062, 474);
            this.tbTaskEntry.TabIndex = 6;
            this.tbTaskEntry.SelectedIndexChanged += new System.EventHandler(this.tbTaskEntry_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.Lavender;
            this.Add.Controls.Add(this.LblRevDate);
            this.Add.Controls.Add(this.dateTimePicker1);
            this.Add.Controls.Add(this.txtRevDate);
            this.Add.Controls.Add(this.LblRevisionNo);
            this.Add.Controls.Add(this.txtRevNo);
            this.Add.Controls.Add(this.ChkRevisionNo);
            this.Add.Controls.Add(this.txtAccountYear);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.cmbTaskType);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.Btnsubmit);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.FlxTaskEntry);
            this.Add.Controls.Add(this.txtEntryNo);
            this.Add.Controls.Add(this.dtp);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.txtEntryDate);
            this.Add.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 25);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1054, 445);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // LblRevDate
            // 
            this.LblRevDate.AutoSize = true;
            this.LblRevDate.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRevDate.Location = new System.Drawing.Point(615, 46);
            this.LblRevDate.Name = "LblRevDate";
            this.LblRevDate.Size = new System.Drawing.Size(99, 16);
            this.LblRevDate.TabIndex = 43;
            this.LblRevDate.Text = "RevisionDate :";
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(812, 43);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(20, 22);
            this.dateTimePicker1.TabIndex = 42;
            // 
            // txtRevDate
            // 
            this.txtRevDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRevDate.Location = new System.Drawing.Point(717, 43);
            this.txtRevDate.Name = "txtRevDate";
            this.txtRevDate.Size = new System.Drawing.Size(100, 22);
            this.txtRevDate.TabIndex = 41;
            // 
            // LblRevisionNo
            // 
            this.LblRevisionNo.AutoSize = true;
            this.LblRevisionNo.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRevisionNo.Location = new System.Drawing.Point(627, 15);
            this.LblRevisionNo.Name = "LblRevisionNo";
            this.LblRevisionNo.Size = new System.Drawing.Size(87, 16);
            this.LblRevisionNo.TabIndex = 40;
            this.LblRevisionNo.Text = "RevisionNo :";
            // 
            // txtRevNo
            // 
            this.txtRevNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRevNo.Location = new System.Drawing.Point(717, 13);
            this.txtRevNo.Name = "txtRevNo";
            this.txtRevNo.Size = new System.Drawing.Size(100, 22);
            this.txtRevNo.TabIndex = 39;
            // 
            // ChkRevisionNo
            // 
            this.ChkRevisionNo.AutoSize = true;
            this.ChkRevisionNo.Location = new System.Drawing.Point(498, 46);
            this.ChkRevisionNo.Name = "ChkRevisionNo";
            this.ChkRevisionNo.Size = new System.Drawing.Size(95, 20);
            this.ChkRevisionNo.TabIndex = 38;
            this.ChkRevisionNo.Text = "Revision No";
            this.ChkRevisionNo.UseVisualStyleBackColor = true;
            this.ChkRevisionNo.CheckedChanged += new System.EventHandler(this.ChkRevisionNo_CheckedChanged);
            // 
            // txtAccountYear
            // 
            this.txtAccountYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtAccountYear.Location = new System.Drawing.Point(223, 14);
            this.txtAccountYear.Name = "txtAccountYear";
            this.txtAccountYear.Size = new System.Drawing.Size(124, 22);
            this.txtAccountYear.TabIndex = 37;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(61, 48);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(74, 16);
            this.label4.TabIndex = 36;
            this.label4.Text = "TaskType :";
            // 
            // cmbTaskType
            // 
            this.cmbTaskType.BackColor = System.Drawing.SystemColors.Window;
            this.cmbTaskType.FormattingEnabled = true;
            this.cmbTaskType.Items.AddRange(new object[] {
            "InHouse",
            "OutDoor"});
            this.cmbTaskType.Location = new System.Drawing.Point(137, 47);
            this.cmbTaskType.Name = "cmbTaskType";
            this.cmbTaskType.Size = new System.Drawing.Size(169, 24);
            this.cmbTaskType.TabIndex = 35;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnCancel.Location = new System.Drawing.Point(498, 400);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 34;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // Btnsubmit
            // 
            this.Btnsubmit.BackColor = System.Drawing.Color.White;
            this.Btnsubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnsubmit.BackgroundImage")));
            this.Btnsubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnsubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnsubmit.ForeColor = System.Drawing.Color.White;
            this.Btnsubmit.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.Btnsubmit.Location = new System.Drawing.Point(392, 400);
            this.Btnsubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Btnsubmit.Name = "Btnsubmit";
            this.Btnsubmit.Size = new System.Drawing.Size(100, 34);
            this.Btnsubmit.TabIndex = 33;
            this.Btnsubmit.Text = "&Submit";
            this.Btnsubmit.UseVisualStyleBackColor = false;
            this.Btnsubmit.Click += new System.EventHandler(this.Btnsubmit_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.Lavender;
            this.Edit.Controls.Add(this.TaskEntryEdit);
            this.Edit.Controls.Add(this.txtSTaskEntry);
            this.Edit.Controls.Add(this.label3);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 25);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1054, 445);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // TaskEntryEdit
            // 
            this.TaskEntryEdit.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.TaskEntryEdit.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.TaskEntryEdit.ColumnHeadersHeight = 40;
            this.TaskEntryEdit.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.TaskEntryEdit.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.LeaveRequestNio,
            this.LeaveRequestDate,
            this.Column3,
            this.Column1,
            this.Column2});
            this.TaskEntryEdit.GridColor = System.Drawing.Color.Black;
            this.TaskEntryEdit.Location = new System.Drawing.Point(20, 57);
            this.TaskEntryEdit.Name = "TaskEntryEdit";
            this.TaskEntryEdit.RowHeadersWidth = 70;
            this.TaskEntryEdit.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.TaskEntryEdit.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.TaskEntryEdit.Size = new System.Drawing.Size(985, 371);
            this.TaskEntryEdit.TabIndex = 6677;
            this.TaskEntryEdit.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.TaskEntryEdit_CellContentClick_1);
            // 
            // LeaveRequestNio
            // 
            this.LeaveRequestNio.HeaderText = "Entry No";
            this.LeaveRequestNio.Name = "LeaveRequestNio";
            this.LeaveRequestNio.ReadOnly = true;
            this.LeaveRequestNio.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveRequestNio.Width = 240;
            // 
            // LeaveRequestDate
            // 
            this.LeaveRequestDate.HeaderText = "Entry Date";
            this.LeaveRequestDate.Name = "LeaveRequestDate";
            this.LeaveRequestDate.ReadOnly = true;
            this.LeaveRequestDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveRequestDate.Width = 200;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Emp Code";
            this.Column3.Name = "Column3";
            this.Column3.Width = 150;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Edit";
            this.Column1.Name = "Column1";
            this.Column1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            this.Column1.Width = 150;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Delete";
            this.Column2.Name = "Column2";
            this.Column2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            this.Column2.Width = 150;
            // 
            // txtSTaskEntry
            // 
            this.txtSTaskEntry.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSTaskEntry.Location = new System.Drawing.Point(321, 17);
            this.txtSTaskEntry.Name = "txtSTaskEntry";
            this.txtSTaskEntry.Size = new System.Drawing.Size(234, 22);
            this.txtSTaskEntry.TabIndex = 6676;
            this.txtSTaskEntry.TextChanged += new System.EventHandler(this.txtSTaskEntry_TextChanged);
            this.txtSTaskEntry.DoubleClick += new System.EventHandler(this.txtSTaskEntry_DoubleClick);
            this.txtSTaskEntry.Enter += new System.EventHandler(this.txtSTaskEntry_Enter);
            this.txtSTaskEntry.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtSTaskEntry_KeyDown);
            this.txtSTaskEntry.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtSTaskEntry_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(252, 19);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(69, 16);
            this.label3.TabIndex = 6675;
            this.label3.Text = "Entry No :";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(599, 10);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(112, 41);
            this.BtnShowAll.TabIndex = 6674;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // EntryNo
            // 
            dataGridViewCellStyle2.BackColor = System.Drawing.Color.White;
            this.EntryNo.DefaultCellStyle = dataGridViewCellStyle2;
            this.EntryNo.HeaderText = "Entry No";
            this.EntryNo.Name = "EntryNo";
            this.EntryNo.ReadOnly = true;
            this.EntryNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EntryNo.Width = 240;
            // 
            // EntryDate
            // 
            this.EntryDate.HeaderText = "Entry Date";
            this.EntryDate.Name = "EntryDate";
            this.EntryDate.ReadOnly = true;
            this.EntryDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EntryDate.Width = 180;
            // 
            // TaskEntry
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1063, 472);
            this.Controls.Add(this.tbTaskEntry);
            this.Name = "TaskEntry";
            this.Text = "Task Entry";
            this.Load += new System.EventHandler(this.TaskEntry_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlxTaskEntry)).EndInit();
            this.tbTaskEntry.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.TaskEntryEdit)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TextBox txtEntryNo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox txtEntryDate;
        private System.Windows.Forms.DateTimePicker dtp;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxTaskEntry;
        private System.Windows.Forms.TabControl tbTaskEntry;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button Btnsubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TextBox txtSTaskEntry;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox cmbTaskType;
        private System.Windows.Forms.TextBox txtAccountYear;
        private DataGridViewEx TaskEntryEdit1;
        private System.Windows.Forms.DataGridViewTextBoxColumn EntryNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn EntryDate;
        private TNumEditDataGridViewColumn EmpCode;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.CheckBox ChkRevisionNo;
        private System.Windows.Forms.Label LblRevDate;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox txtRevDate;
        private System.Windows.Forms.Label LblRevisionNo;
        private System.Windows.Forms.TextBox txtRevNo;
        private DataGridViewEx TaskEntryEdit;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveRequestNio;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveRequestDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column3;
        private System.Windows.Forms.DataGridViewImageColumn Column1;
        private System.Windows.Forms.DataGridViewImageColumn Column2;
    }
}