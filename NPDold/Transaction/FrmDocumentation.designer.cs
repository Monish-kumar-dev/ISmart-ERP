namespace SWOT_MFG
{
    partial class FrmDocumentation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmDocumentation));
            this.TbPotential = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.TxtApprovedBy = new System.Windows.Forms.TextBox();
            this.TxtPreparedBy = new System.Windows.Forms.TextBox();
            this.label12 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.LblInsRow = new System.Windows.Forms.Label();
            this.FlxGrdDoc = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label11 = new System.Windows.Forms.Label();
            this.label9 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.lblhelp1 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtEntryDate = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtCustomerCode = new System.Windows.Forms.TextBox();
            this.TxtPartName = new System.Windows.Forms.TextBox();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.TxtPartNo = new System.Windows.Forms.TextBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.LblFMEANo = new System.Windows.Forms.Label();
            this.LblProcessRes = new System.Windows.Forms.Label();
            this.LblModelYear = new System.Windows.Forms.Label();
            this.LblItem = new System.Windows.Forms.Label();
            this.LblPartNo = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdEditDocumentation = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblHelp = new System.Windows.Forms.Label();
            this.TxtSEntryNo = new System.Windows.Forms.TextBox();
            this.LblSEntryNo = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn9 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn10 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn11 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn12 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn13 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TbPotential.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdDoc)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditDocumentation)).BeginInit();
            this.SuspendLayout();
            // 
            // TbPotential
            // 
            this.TbPotential.Controls.Add(this.Add);
            this.TbPotential.Controls.Add(this.Edit);
            this.TbPotential.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbPotential.Location = new System.Drawing.Point(0, 0);
            this.TbPotential.Name = "TbPotential";
            this.TbPotential.SelectedIndex = 0;
            this.TbPotential.Size = new System.Drawing.Size(991, 506);
            this.TbPotential.TabIndex = 0;
            this.TbPotential.SelectedIndexChanged += new System.EventHandler(this.TbPotential_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.TxtApprovedBy);
            this.Add.Controls.Add(this.TxtPreparedBy);
            this.Add.Controls.Add(this.label12);
            this.Add.Controls.Add(this.label8);
            this.Add.Controls.Add(this.LblDelRow);
            this.Add.Controls.Add(this.LblInsRow);
            this.Add.Controls.Add(this.FlxGrdDoc);
            this.Add.Controls.Add(this.label11);
            this.Add.Controls.Add(this.label9);
            this.Add.Controls.Add(this.TxtLocationName);
            this.Add.Controls.Add(this.TxtLocationCode);
            this.Add.Controls.Add(this.label10);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.lblhelp1);
            this.Add.Controls.Add(this.label7);
            this.Add.Controls.Add(this.TxtEntryDate);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtCustomerCode);
            this.Add.Controls.Add(this.TxtPartName);
            this.Add.Controls.Add(this.TxtCustName);
            this.Add.Controls.Add(this.TxtPartNo);
            this.Add.Controls.Add(this.TxtAccYear);
            this.Add.Controls.Add(this.TxtEntryNo);
            this.Add.Controls.Add(this.LblFMEANo);
            this.Add.Controls.Add(this.LblProcessRes);
            this.Add.Controls.Add(this.LblModelYear);
            this.Add.Controls.Add(this.LblItem);
            this.Add.Controls.Add(this.LblPartNo);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(983, 478);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // TxtApprovedBy
            // 
            this.TxtApprovedBy.BackColor = System.Drawing.Color.White;
            this.TxtApprovedBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtApprovedBy.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtApprovedBy.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtApprovedBy.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtApprovedBy.Location = new System.Drawing.Point(737, 398);
            this.TxtApprovedBy.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtApprovedBy.MaxLength = 20;
            this.TxtApprovedBy.Name = "TxtApprovedBy";
            this.TxtApprovedBy.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtApprovedBy.Size = new System.Drawing.Size(131, 23);
            this.TxtApprovedBy.TabIndex = 19729;
            this.TxtApprovedBy.Tag = "S Approved By";
            this.TxtApprovedBy.DoubleClick += new System.EventHandler(this.TxtApprovedBy_DoubleClick);
            this.TxtApprovedBy.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtApprovedBy_KeyDown);
            // 
            // TxtPreparedBy
            // 
            this.TxtPreparedBy.BackColor = System.Drawing.Color.White;
            this.TxtPreparedBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPreparedBy.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPreparedBy.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPreparedBy.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPreparedBy.Location = new System.Drawing.Point(112, 408);
            this.TxtPreparedBy.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtPreparedBy.MaxLength = 20;
            this.TxtPreparedBy.Name = "TxtPreparedBy";
            this.TxtPreparedBy.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPreparedBy.Size = new System.Drawing.Size(131, 23);
            this.TxtPreparedBy.TabIndex = 19728;
            this.TxtPreparedBy.Tag = "S Prepared By";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.Location = new System.Drawing.Point(650, 400);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(81, 15);
            this.label12.TabIndex = 19727;
            this.label12.Text = "Approved By :";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(26, 410);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(79, 15);
            this.label8.TabIndex = 19726;
            this.label8.Text = "Prepared By :";
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblDelRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(566, 136);
            this.LblDelRow.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(131, 15);
            this.LblDelRow.TabIndex = 19723;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            // 
            // LblInsRow
            // 
            this.LblInsRow.AutoSize = true;
            this.LblInsRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblInsRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsRow.Location = new System.Drawing.Point(137, 136);
            this.LblInsRow.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblInsRow.Name = "LblInsRow";
            this.LblInsRow.Size = new System.Drawing.Size(129, 15);
            this.LblInsRow.TabIndex = 19722;
            this.LblInsRow.Text = "Press F3 To Insert Row";
            // 
            // FlxGrdDoc
            // 
            this.FlxGrdDoc.ColumnInfo = resources.GetString("FlxGrdDoc.ColumnInfo");
            this.FlxGrdDoc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdDoc.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxGrdDoc.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdDoc.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdDoc.Location = new System.Drawing.Point(10, 154);
            this.FlxGrdDoc.Name = "FlxGrdDoc";
            this.FlxGrdDoc.Rows.Count = 4;
            this.FlxGrdDoc.Rows.DefaultSize = 20;
            this.FlxGrdDoc.Rows.Fixed = 2;
            this.FlxGrdDoc.Rows.MaxSize = 40;
            this.FlxGrdDoc.Rows.MinSize = 20;
            this.FlxGrdDoc.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlxGrdDoc.ShowCursor = true;
            this.FlxGrdDoc.Size = new System.Drawing.Size(957, 238);
            this.FlxGrdDoc.StyleInfo = resources.GetString("FlxGrdDoc.StyleInfo");
            this.FlxGrdDoc.TabIndex = 10;
            this.FlxGrdDoc.Tag = "SSOOOOOOOOOOOOOOOOOO";
            this.FlxGrdDoc.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxGrdDoc_KeyDown);
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.ForeColor = System.Drawing.Color.Blue;
            this.label11.Location = new System.Drawing.Point(419, 26);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(101, 15);
            this.label11.TabIndex = 66;
            this.label11.Text = "Press F1 For Help";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Blue;
            this.label9.Location = new System.Drawing.Point(400, 29);
            this.label9.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(16, 15);
            this.label9.TabIndex = 65;
            this.label9.Text = "* ";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(202, 24);
            this.TxtLocationName.MaxLength = 15;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(191, 23);
            this.TxtLocationName.TabIndex = 2;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(112, 24);
            this.TxtLocationCode.MaxLength = 5;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(91, 23);
            this.TxtLocationCode.TabIndex = 1;
            this.TxtLocationCode.Tag = "S Location";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(46, 29);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(59, 15);
            this.label10.TabIndex = 64;
            this.label10.Text = "Location :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(272, 76);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(16, 15);
            this.label5.TabIndex = 59;
            this.label5.Text = "* ";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(852, 49);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(16, 15);
            this.label4.TabIndex = 58;
            this.label4.Text = "* ";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(272, 54);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(16, 15);
            this.label3.TabIndex = 57;
            this.label3.Text = "* ";
            // 
            // lblhelp1
            // 
            this.lblhelp1.AutoSize = true;
            this.lblhelp1.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp1.Location = new System.Drawing.Point(287, 76);
            this.lblhelp1.Name = "lblhelp1";
            this.lblhelp1.Size = new System.Drawing.Size(101, 15);
            this.lblhelp1.TabIndex = 56;
            this.lblhelp1.Text = "Press F1 For Help";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(863, 453);
            this.label7.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(113, 15);
            this.label7.TabIndex = 55;
            this.label7.Text = "* Mandatory Fields";
            // 
            // TxtEntryDate
            // 
            this.TxtEntryDate.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.TxtEntryDate.Location = new System.Drawing.Point(737, 49);
            this.TxtEntryDate.Name = "TxtEntryDate";
            this.TxtEntryDate.Size = new System.Drawing.Size(108, 23);
            this.TxtEntryDate.TabIndex = 5;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(662, 55);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(69, 15);
            this.label1.TabIndex = 48;
            this.label1.Text = "Entry Date :";
            // 
            // TxtCustomerCode
            // 
            this.TxtCustomerCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomerCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustomerCode.Location = new System.Drawing.Point(112, 100);
            this.TxtCustomerCode.MaxLength = 20;
            this.TxtCustomerCode.Name = "TxtCustomerCode";
            this.TxtCustomerCode.ReadOnly = true;
            this.TxtCustomerCode.Size = new System.Drawing.Size(154, 23);
            this.TxtCustomerCode.TabIndex = 8;
            this.TxtCustomerCode.Tag = "S CustomerCode";
            this.TxtCustomerCode.DoubleClick += new System.EventHandler(this.TxtCustomerCode_DoubleClick);
            this.TxtCustomerCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustomerCode_KeyDown);
            this.TxtCustomerCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustomerCode_KeyPress);
            // 
            // TxtPartName
            // 
            this.TxtPartName.BackColor = System.Drawing.Color.White;
            this.TxtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartName.Location = new System.Drawing.Point(737, 75);
            this.TxtPartName.MaxLength = 150;
            this.TxtPartName.Name = "TxtPartName";
            this.TxtPartName.ReadOnly = true;
            this.TxtPartName.Size = new System.Drawing.Size(207, 21);
            this.TxtPartName.TabIndex = 7;
            // 
            // TxtCustName
            // 
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustName.Location = new System.Drawing.Point(737, 99);
            this.TxtCustName.MaxLength = 150;
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.ReadOnly = true;
            this.TxtCustName.Size = new System.Drawing.Size(207, 21);
            this.TxtCustName.TabIndex = 9;
            // 
            // TxtPartNo
            // 
            this.TxtPartNo.BackColor = System.Drawing.Color.White;
            this.TxtPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartNo.Location = new System.Drawing.Point(112, 75);
            this.TxtPartNo.MaxLength = 20;
            this.TxtPartNo.Name = "TxtPartNo";
            this.TxtPartNo.ReadOnly = true;
            this.TxtPartNo.Size = new System.Drawing.Size(154, 23);
            this.TxtPartNo.TabIndex = 6;
            this.TxtPartNo.Tag = "S PartNo";
            this.TxtPartNo.DoubleClick += new System.EventHandler(this.TxtPartNo_DoubleClick);
            this.TxtPartNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartNo_KeyDown);
            this.TxtPartNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartNo_KeyPress);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.White;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.Location = new System.Drawing.Point(179, 49);
            this.TxtAccYear.MaxLength = 15;
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.Size = new System.Drawing.Size(86, 23);
            this.TxtAccYear.TabIndex = 4;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BackColor = System.Drawing.Color.White;
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryNo.Location = new System.Drawing.Point(112, 49);
            this.TxtEntryNo.MaxLength = 5;
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(68, 23);
            this.TxtEntryNo.TabIndex = 3;
            this.TxtEntryNo.Tag = "S Entry No";
            // 
            // LblFMEANo
            // 
            this.LblFMEANo.AutoSize = true;
            this.LblFMEANo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFMEANo.Location = new System.Drawing.Point(661, 81);
            this.LblFMEANo.Name = "LblFMEANo";
            this.LblFMEANo.Size = new System.Drawing.Size(70, 15);
            this.LblFMEANo.TabIndex = 29;
            this.LblFMEANo.Text = "Part Name :";
            // 
            // LblProcessRes
            // 
            this.LblProcessRes.AutoSize = true;
            this.LblProcessRes.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblProcessRes.Location = new System.Drawing.Point(632, 104);
            this.LblProcessRes.Name = "LblProcessRes";
            this.LblProcessRes.Size = new System.Drawing.Size(99, 15);
            this.LblProcessRes.TabIndex = 27;
            this.LblProcessRes.Text = "Customer Name :";
            // 
            // LblModelYear
            // 
            this.LblModelYear.AutoSize = true;
            this.LblModelYear.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblModelYear.Location = new System.Drawing.Point(10, 104);
            this.LblModelYear.Name = "LblModelYear";
            this.LblModelYear.Size = new System.Drawing.Size(95, 15);
            this.LblModelYear.TabIndex = 26;
            this.LblModelYear.Text = "Customer Code :";
            // 
            // LblItem
            // 
            this.LblItem.AutoSize = true;
            this.LblItem.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItem.Location = new System.Drawing.Point(51, 76);
            this.LblItem.Name = "LblItem";
            this.LblItem.Size = new System.Drawing.Size(54, 15);
            this.LblItem.TabIndex = 25;
            this.LblItem.Text = "Part No :";
            // 
            // LblPartNo
            // 
            this.LblPartNo.AutoSize = true;
            this.LblPartNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPartNo.Location = new System.Drawing.Point(46, 54);
            this.LblPartNo.Name = "LblPartNo";
            this.LblPartNo.Size = new System.Drawing.Size(59, 15);
            this.LblPartNo.TabIndex = 24;
            this.LblPartNo.Text = "Entry No :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(515, 440);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(6, 3, 6, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(90, 32);
            this.BtnCancel.TabIndex = 12;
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
            this.BtnSubmit.Location = new System.Drawing.Point(422, 440);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(6, 3, 6, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(90, 32);
            this.BtnSubmit.TabIndex = 11;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.GrdEditDocumentation);
            this.Edit.Controls.Add(this.LblHelp);
            this.Edit.Controls.Add(this.TxtSEntryNo);
            this.Edit.Controls.Add(this.LblSEntryNo);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(983, 478);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // GrdEditDocumentation
            // 
            this.GrdEditDocumentation.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdEditDocumentation.ColumnInfo = resources.GetString("GrdEditDocumentation.ColumnInfo");
            this.GrdEditDocumentation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdEditDocumentation.Location = new System.Drawing.Point(12, 69);
            this.GrdEditDocumentation.Name = "GrdEditDocumentation";
            this.GrdEditDocumentation.Rows.Count = 2;
            this.GrdEditDocumentation.Rows.DefaultSize = 20;
            this.GrdEditDocumentation.Size = new System.Drawing.Size(945, 428);
            this.GrdEditDocumentation.StyleInfo = resources.GetString("GrdEditDocumentation.StyleInfo");
            this.GrdEditDocumentation.TabIndex = 439;
            this.GrdEditDocumentation.TabStop = false;
            this.GrdEditDocumentation.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdEditDocumentation_MouseClick);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(411, 28);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(102, 15);
            this.LblHelp.TabIndex = 2;
            this.LblHelp.Text = "Press F1 For Help";
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BackColor = System.Drawing.Color.White;
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Location = new System.Drawing.Point(250, 24);
            this.TxtSEntryNo.Name = "TxtSEntryNo";
            this.TxtSEntryNo.ReadOnly = true;
            this.TxtSEntryNo.Size = new System.Drawing.Size(153, 23);
            this.TxtSEntryNo.TabIndex = 1;
            this.TxtSEntryNo.TextAlignChanged += new System.EventHandler(this.TxtSEntryNo_TextAlignChanged);
            this.TxtSEntryNo.TextChanged += new System.EventHandler(this.TxtSEntryNo_TextChanged);
            this.TxtSEntryNo.DoubleClick += new System.EventHandler(this.TxtSEntryNo_DoubleClick);
            this.TxtSEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEntryNo_KeyDown);
            this.TxtSEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEntryNo_KeyPress);
            // 
            // LblSEntryNo
            // 
            this.LblSEntryNo.AutoSize = true;
            this.LblSEntryNo.Location = new System.Drawing.Point(183, 27);
            this.LblSEntryNo.Name = "LblSEntryNo";
            this.LblSEntryNo.Size = new System.Drawing.Size(59, 15);
            this.LblSEntryNo.TabIndex = 0;
            this.LblSEntryNo.Text = "Entry No :";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(609, 17);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(6, 3, 6, 3);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(105, 37);
            this.BtnShowAll.TabIndex = 4;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Entry No";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Part No";
            this.dataGridViewTextBoxColumn2.MaxInputLength = 50;
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 150;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "Part Name";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            this.dataGridViewTextBoxColumn3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn3.Width = 200;
            // 
            // dataGridViewTextBoxColumn7
            // 
            this.dataGridViewTextBoxColumn7.HeaderText = "Potential Cause\'s/Machanism\'s of Failure";
            this.dataGridViewTextBoxColumn7.MaxInputLength = 50;
            this.dataGridViewTextBoxColumn7.Name = "dataGridViewTextBoxColumn7";
            this.dataGridViewTextBoxColumn7.Width = 150;
            // 
            // dataGridViewTextBoxColumn8
            // 
            this.dataGridViewTextBoxColumn8.HeaderText = "Occur";
            this.dataGridViewTextBoxColumn8.MaxInputLength = 100;
            this.dataGridViewTextBoxColumn8.Name = "dataGridViewTextBoxColumn8";
            // 
            // dataGridViewTextBoxColumn9
            // 
            this.dataGridViewTextBoxColumn9.HeaderText = "Current Process Control Prevention";
            this.dataGridViewTextBoxColumn9.Name = "dataGridViewTextBoxColumn9";
            this.dataGridViewTextBoxColumn9.Width = 150;
            // 
            // dataGridViewTextBoxColumn10
            // 
            this.dataGridViewTextBoxColumn10.HeaderText = "Current Process Control Detection";
            this.dataGridViewTextBoxColumn10.Name = "dataGridViewTextBoxColumn10";
            this.dataGridViewTextBoxColumn10.Width = 150;
            // 
            // dataGridViewTextBoxColumn11
            // 
            this.dataGridViewTextBoxColumn11.HeaderText = "Detec";
            this.dataGridViewTextBoxColumn11.Name = "dataGridViewTextBoxColumn11";
            // 
            // dataGridViewTextBoxColumn12
            // 
            this.dataGridViewTextBoxColumn12.HeaderText = "R.P.N";
            this.dataGridViewTextBoxColumn12.Name = "dataGridViewTextBoxColumn12";
            // 
            // dataGridViewTextBoxColumn13
            // 
            this.dataGridViewTextBoxColumn13.HeaderText = "Recommeded Actions";
            this.dataGridViewTextBoxColumn13.Name = "dataGridViewTextBoxColumn13";
            // 
            // FrmDocumentation
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(993, 504);
            this.Controls.Add(this.TbPotential);
            this.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmDocumentation";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Documentation / Activity Requirements,Responsibility - All Applicable Dept";
            this.Activated += new System.EventHandler(this.FrmDocumentation_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmDocumentation_FormClosing);
            this.Load += new System.EventHandler(this.FrmDocumentation_Load);
            this.TbPotential.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdDoc)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditDocumentation)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbPotential;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.TextBox TxtSEntryNo;
        private System.Windows.Forms.Label LblSEntryNo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TextBox TxtCustomerCode;
        private System.Windows.Forms.TextBox TxtPartName;
        private System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.TextBox TxtPartNo;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Label LblFMEANo;
        private System.Windows.Forms.Label LblProcessRes;
        private System.Windows.Forms.Label LblModelYear;
        private System.Windows.Forms.Label LblItem;
        private System.Windows.Forms.Label LblPartNo;
        private System.Windows.Forms.DateTimePicker TxtEntryDate;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn7;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn8;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn9;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn10;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn11;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn12;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn13;
        private CalendarColumn calendarColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn14;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn15;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn16;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn17;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn18;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn19;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn20;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn21;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn22;
        private System.Windows.Forms.Label lblhelp1;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label10;
        private CalendarColumn Column14;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdDoc;
        private System.Windows.Forms.Label LblInsRow;
        private System.Windows.Forms.Label LblDelRow;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdEditDocumentation;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Label label8;
        public System.Windows.Forms.TextBox TxtPreparedBy;
        public System.Windows.Forms.TextBox TxtApprovedBy;
    }
}