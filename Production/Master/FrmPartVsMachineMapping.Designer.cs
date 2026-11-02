namespace SWOT_MFG
{
    partial class FrmPartVsMachineMapping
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPartVsMachineMapping));
            this.TbControl = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.GrpMain = new System.Windows.Forms.GroupBox();
            this.label12 = new System.Windows.Forms.Label();
            this.TxtManPower = new System.Windows.Forms.TextBox();
            this.TxtMinorSetting = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.TxtMajorSetting = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.label9 = new System.Windows.Forms.Label();
            this.TxtCycleTime = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtLine = new System.Windows.Forms.TextBox();
            this.LblHelp2 = new System.Windows.Forms.Label();
            this.LblInsRow = new System.Windows.Forms.Label();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.label20 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtPreparedBy = new System.Windows.Forms.TextBox();
            this.label46 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.FlxGrdPartVsMcMap = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.PanelAlterTool = new System.Windows.Forms.Panel();
            this.label14 = new System.Windows.Forms.Label();
            this.TxtReturnItemcodTool = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.LblLHeight = new System.Windows.Forms.Label();
            this.TxtInOpCode = new System.Windows.Forms.TextBox();
            this.FlxGrdAlterTool = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnSCancel = new System.Windows.Forms.Button();
            this.BtnSOk = new System.Windows.Forms.Button();
            this.label15 = new System.Windows.Forms.Label();
            this.TxtInPartName = new System.Windows.Forms.TextBox();
            this.label17 = new System.Windows.Forms.Label();
            this.TxtInPartNo = new System.Windows.Forms.TextBox();
            this.label18 = new System.Windows.Forms.Label();
            this.textBox4 = new System.Windows.Forms.TextBox();
            this.PanelItemList = new System.Windows.Forms.Panel();
            this.label13 = new System.Windows.Forms.Label();
            this.TxtPartNo = new System.Windows.Forms.TextBox();
            this.FlxGrdAlterMachine = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblItemF3 = new System.Windows.Forms.Label();
            this.LblItemF2Del = new System.Windows.Forms.Label();
            this.LblItemF1 = new System.Windows.Forms.Label();
            this.label36 = new System.Windows.Forms.Label();
            this.TxtOpCode = new System.Windows.Forms.TextBox();
            this.BtnICancel = new System.Windows.Forms.Button();
            this.BtnIOk = new System.Windows.Forms.Button();
            this.label39 = new System.Windows.Forms.Label();
            this.TxtPartName = new System.Windows.Forms.TextBox();
            this.label41 = new System.Windows.Forms.Label();
            this.TxtRetItemCode = new System.Windows.Forms.TextBox();
            this.label42 = new System.Windows.Forms.Label();
            this.textBox15 = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TxtEPartNo = new System.Windows.Forms.TextBox();
            this.label40 = new System.Windows.Forms.Label();
            this.FlxGrdEPartVsMachine = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TbControl.SuspendLayout();
            this.Add.SuspendLayout();
            this.GrpMain.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdPartVsMcMap)).BeginInit();
            this.PanelAlterTool.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdAlterTool)).BeginInit();
            this.PanelItemList.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdAlterMachine)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdEPartVsMachine)).BeginInit();
            this.SuspendLayout();
            // 
            // TbControl
            // 
            this.TbControl.Controls.Add(this.Add);
            this.TbControl.Controls.Add(this.Edit);
            this.TbControl.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbControl.Location = new System.Drawing.Point(1, 0);
            this.TbControl.Name = "TbControl";
            this.TbControl.SelectedIndex = 0;
            this.TbControl.Size = new System.Drawing.Size(1246, 477);
            this.TbControl.TabIndex = 0;
            this.TbControl.SelectedIndexChanged += new System.EventHandler(this.TbControl_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(225)))), ((int)(((byte)(235)))), ((int)(((byte)(250)))));
            this.Add.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Add.Controls.Add(this.GrpMain);
            this.Add.Controls.Add(this.PanelAlterTool);
            this.Add.Controls.Add(this.PanelItemList);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1238, 449);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // GrpMain
            // 
            this.GrpMain.Controls.Add(this.label12);
            this.GrpMain.Controls.Add(this.TxtManPower);
            this.GrpMain.Controls.Add(this.TxtMinorSetting);
            this.GrpMain.Controls.Add(this.label10);
            this.GrpMain.Controls.Add(this.label11);
            this.GrpMain.Controls.Add(this.TxtMajorSetting);
            this.GrpMain.Controls.Add(this.label8);
            this.GrpMain.Controls.Add(this.label9);
            this.GrpMain.Controls.Add(this.TxtCycleTime);
            this.GrpMain.Controls.Add(this.label6);
            this.GrpMain.Controls.Add(this.label7);
            this.GrpMain.Controls.Add(this.TxtLine);
            this.GrpMain.Controls.Add(this.LblHelp2);
            this.GrpMain.Controls.Add(this.LblInsRow);
            this.GrpMain.Controls.Add(this.LblDelRow);
            this.GrpMain.Controls.Add(this.label20);
            this.GrpMain.Controls.Add(this.label4);
            this.GrpMain.Controls.Add(this.label3);
            this.GrpMain.Controls.Add(this.TxtItemName);
            this.GrpMain.Controls.Add(this.TxtItemCode);
            this.GrpMain.Controls.Add(this.TxtPreparedBy);
            this.GrpMain.Controls.Add(this.label46);
            this.GrpMain.Controls.Add(this.BtnCancel);
            this.GrpMain.Controls.Add(this.BtnSubmit);
            this.GrpMain.Controls.Add(this.FlxGrdPartVsMcMap);
            this.GrpMain.Location = new System.Drawing.Point(0, -1);
            this.GrpMain.Name = "GrpMain";
            this.GrpMain.Size = new System.Drawing.Size(1230, 445);
            this.GrpMain.TabIndex = 0;
            this.GrpMain.TabStop = false;
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.Location = new System.Drawing.Point(975, 49);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(109, 15);
            this.label12.TabIndex = 158;
            this.label12.Text = "No.Of Man Power :";
            this.label12.Visible = false;
            // 
            // TxtManPower
            // 
            this.TxtManPower.BackColor = System.Drawing.Color.White;
            this.TxtManPower.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtManPower.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtManPower.ForeColor = System.Drawing.SystemColors.MenuText;
            this.TxtManPower.Location = new System.Drawing.Point(1087, 45);
            this.TxtManPower.Name = "TxtManPower";
            this.TxtManPower.Size = new System.Drawing.Size(83, 23);
            this.TxtManPower.TabIndex = 157;
            this.TxtManPower.Tag = "";
            this.TxtManPower.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtManPower.Visible = false;
            this.TxtManPower.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtManPower_KeyPress);
            // 
            // TxtMinorSetting
            // 
            this.TxtMinorSetting.BackColor = System.Drawing.Color.White;
            this.TxtMinorSetting.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMinorSetting.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMinorSetting.ForeColor = System.Drawing.SystemColors.MenuText;
            this.TxtMinorSetting.Location = new System.Drawing.Point(679, 44);
            this.TxtMinorSetting.Name = "TxtMinorSetting";
            this.TxtMinorSetting.Size = new System.Drawing.Size(39, 23);
            this.TxtMinorSetting.TabIndex = 4;
            this.TxtMinorSetting.Tag = "";
            this.TxtMinorSetting.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtMinorSetting.Visible = false;
            this.TxtMinorSetting.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMinorSetting_KeyPress);
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.Blue;
            this.label10.Location = new System.Drawing.Point(723, 49);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(13, 15);
            this.label10.TabIndex = 156;
            this.label10.Text = "*";
            this.label10.Visible = false;
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.Location = new System.Drawing.Point(464, 48);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(174, 15);
            this.label11.TabIndex = 155;
            this.label11.Text = "Major && Minor Setting (Mins) :";
            this.label11.Visible = false;
            // 
            // TxtMajorSetting
            // 
            this.TxtMajorSetting.BackColor = System.Drawing.Color.White;
            this.TxtMajorSetting.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMajorSetting.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMajorSetting.ForeColor = System.Drawing.SystemColors.MenuText;
            this.TxtMajorSetting.Location = new System.Drawing.Point(641, 44);
            this.TxtMajorSetting.Name = "TxtMajorSetting";
            this.TxtMajorSetting.Size = new System.Drawing.Size(39, 23);
            this.TxtMajorSetting.TabIndex = 3;
            this.TxtMajorSetting.Tag = "";
            this.TxtMajorSetting.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtMajorSetting.Visible = false;
            this.TxtMajorSetting.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMajorSetting_KeyPress);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(950, 48);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(13, 15);
            this.label8.TabIndex = 153;
            this.label8.Text = "*";
            this.label8.Visible = false;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(749, 47);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(111, 15);
            this.label9.TabIndex = 152;
            this.label9.Text = "Cycle Time in(Sec) :";
            this.label9.Visible = false;
            // 
            // TxtCycleTime
            // 
            this.TxtCycleTime.BackColor = System.Drawing.Color.White;
            this.TxtCycleTime.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCycleTime.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCycleTime.ForeColor = System.Drawing.SystemColors.MenuText;
            this.TxtCycleTime.Location = new System.Drawing.Point(863, 43);
            this.TxtCycleTime.Name = "TxtCycleTime";
            this.TxtCycleTime.Size = new System.Drawing.Size(83, 23);
            this.TxtCycleTime.TabIndex = 2;
            this.TxtCycleTime.Tag = "";
            this.TxtCycleTime.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtCycleTime.Visible = false;
            this.TxtCycleTime.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCycleTime_KeyPress);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(453, 48);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(13, 15);
            this.label6.TabIndex = 150;
            this.label6.Text = "*";
            this.label6.Visible = false;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(239, 47);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(35, 15);
            this.label7.TabIndex = 149;
            this.label7.Text = "Line :";
            this.label7.Visible = false;
            // 
            // TxtLine
            // 
            this.TxtLine.BackColor = System.Drawing.Color.White;
            this.TxtLine.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLine.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLine.ForeColor = System.Drawing.SystemColors.MenuText;
            this.TxtLine.Location = new System.Drawing.Point(277, 43);
            this.TxtLine.Name = "TxtLine";
            this.TxtLine.Size = new System.Drawing.Size(172, 23);
            this.TxtLine.TabIndex = 1;
            this.TxtLine.Tag = "";
            this.TxtLine.Visible = false;
            // 
            // LblHelp2
            // 
            this.LblHelp2.AutoSize = true;
            this.LblHelp2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp2.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp2.Location = new System.Drawing.Point(130, 71);
            this.LblHelp2.Name = "LblHelp2";
            this.LblHelp2.Size = new System.Drawing.Size(102, 15);
            this.LblHelp2.TabIndex = 145;
            this.LblHelp2.Text = "Press F1 For Help";
            this.LblHelp2.Visible = false;
            // 
            // LblInsRow
            // 
            this.LblInsRow.AutoSize = true;
            this.LblInsRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsRow.Location = new System.Drawing.Point(975, 71);
            this.LblInsRow.Name = "LblInsRow";
            this.LblInsRow.Size = new System.Drawing.Size(129, 15);
            this.LblInsRow.TabIndex = 147;
            this.LblInsRow.Text = "Press F3 To Insert Row";
            this.LblInsRow.Visible = false;
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(537, 71);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(131, 15);
            this.LblDelRow.TabIndex = 146;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            this.LblDelRow.Visible = false;
            // 
            // label20
            // 
            this.label20.AutoSize = true;
            this.label20.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label20.ForeColor = System.Drawing.Color.Blue;
            this.label20.Location = new System.Drawing.Point(453, 21);
            this.label20.Name = "label20";
            this.label20.Size = new System.Drawing.Size(13, 15);
            this.label20.TabIndex = 144;
            this.label20.Text = "*";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(789, 20);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(70, 15);
            this.label4.TabIndex = 143;
            this.label4.Text = "Part Name :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(219, 20);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(54, 15);
            this.label3.TabIndex = 142;
            this.label3.Text = "Part No :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(863, 16);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(250, 23);
            this.TxtItemName.TabIndex = 141;
            this.TxtItemName.Tag = "S Part Name";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.ForeColor = System.Drawing.SystemColors.MenuText;
            this.TxtItemCode.Location = new System.Drawing.Point(277, 16);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(172, 23);
            this.TxtItemCode.TabIndex = 0;
            this.TxtItemCode.Tag = "S Part No";
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // TxtPreparedBy
            // 
            this.TxtPreparedBy.BackColor = System.Drawing.Color.White;
            this.TxtPreparedBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPreparedBy.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPreparedBy.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPreparedBy.Location = new System.Drawing.Point(119, 402);
            this.TxtPreparedBy.MaxLength = 75;
            this.TxtPreparedBy.Name = "TxtPreparedBy";
            this.TxtPreparedBy.ReadOnly = true;
            this.TxtPreparedBy.Size = new System.Drawing.Size(150, 23);
            this.TxtPreparedBy.TabIndex = 138;
            this.TxtPreparedBy.Tag = "";
            // 
            // label46
            // 
            this.label46.AutoSize = true;
            this.label46.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label46.Location = new System.Drawing.Point(36, 406);
            this.label46.Name = "label46";
            this.label46.Size = new System.Drawing.Size(79, 15);
            this.label46.TabIndex = 139;
            this.label46.Text = "Prepared By :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.SystemColors.HotTrack;
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(624, 404);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(90, 32);
            this.BtnCancel.TabIndex = 7;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.SystemColors.HotTrack;
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(534, 404);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(90, 32);
            this.BtnSubmit.TabIndex = 6;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // FlxGrdPartVsMcMap
            // 
            this.FlxGrdPartVsMcMap.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.FlxGrdPartVsMcMap.AutoGenerateColumns = false;
            this.FlxGrdPartVsMcMap.BackColor = System.Drawing.Color.White;
            this.FlxGrdPartVsMcMap.ColumnInfo = resources.GetString("FlxGrdPartVsMcMap.ColumnInfo");
            this.FlxGrdPartVsMcMap.Font = new System.Drawing.Font("Calibri", 9.75F);
            this.FlxGrdPartVsMcMap.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxGrdPartVsMcMap.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdPartVsMcMap.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdPartVsMcMap.Location = new System.Drawing.Point(7, 89);
            this.FlxGrdPartVsMcMap.Name = "FlxGrdPartVsMcMap";
            this.FlxGrdPartVsMcMap.Rows.Count = 2;
            this.FlxGrdPartVsMcMap.Rows.DefaultSize = 20;
            this.FlxGrdPartVsMcMap.ShowCursor = true;
            this.FlxGrdPartVsMcMap.Size = new System.Drawing.Size(1230, 308);
            this.FlxGrdPartVsMcMap.StyleInfo = resources.GetString("FlxGrdPartVsMcMap.StyleInfo");
            this.FlxGrdPartVsMcMap.TabIndex = 5;
            this.FlxGrdPartVsMcMap.Tag = "";
            this.FlxGrdPartVsMcMap.LeaveCell += new System.EventHandler(this.FlxGrdPartVsMcMap_LeaveCell);
            this.FlxGrdPartVsMcMap.EnterCell += new System.EventHandler(this.FlxGrdPartVsMcMap_EnterCell);
            this.FlxGrdPartVsMcMap.Click += new System.EventHandler(this.FlxGrdPartVsMcMap_Click);
            this.FlxGrdPartVsMcMap.DoubleClick += new System.EventHandler(this.FlxGrdPartVsMcMap_DoubleClick);
            this.FlxGrdPartVsMcMap.Enter += new System.EventHandler(this.FlxGrdPartVsMcMap_Enter);
            this.FlxGrdPartVsMcMap.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxGrdPartVsMcMap_KeyDown);
            this.FlxGrdPartVsMcMap.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxGrdPartVsMcMap_KeyPress);
            this.FlxGrdPartVsMcMap.Leave += new System.EventHandler(this.FlxGrdPartVsMcMap_Leave);
            // 
            // PanelAlterTool
            // 
            this.PanelAlterTool.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.PanelAlterTool.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.PanelAlterTool.Controls.Add(this.label14);
            this.PanelAlterTool.Controls.Add(this.TxtReturnItemcodTool);
            this.PanelAlterTool.Controls.Add(this.label1);
            this.PanelAlterTool.Controls.Add(this.label2);
            this.PanelAlterTool.Controls.Add(this.label5);
            this.PanelAlterTool.Controls.Add(this.LblLHeight);
            this.PanelAlterTool.Controls.Add(this.TxtInOpCode);
            this.PanelAlterTool.Controls.Add(this.FlxGrdAlterTool);
            this.PanelAlterTool.Controls.Add(this.BtnSCancel);
            this.PanelAlterTool.Controls.Add(this.BtnSOk);
            this.PanelAlterTool.Controls.Add(this.label15);
            this.PanelAlterTool.Controls.Add(this.TxtInPartName);
            this.PanelAlterTool.Controls.Add(this.label17);
            this.PanelAlterTool.Controls.Add(this.TxtInPartNo);
            this.PanelAlterTool.Controls.Add(this.label18);
            this.PanelAlterTool.Controls.Add(this.textBox4);
            this.PanelAlterTool.Location = new System.Drawing.Point(238, 20);
            this.PanelAlterTool.Name = "PanelAlterTool";
            this.PanelAlterTool.Size = new System.Drawing.Size(992, 346);
            this.PanelAlterTool.TabIndex = 656;
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.Location = new System.Drawing.Point(313, 23);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(106, 15);
            this.label14.TabIndex = 660;
            this.label14.Text = "Return Item Code :";
            // 
            // TxtReturnItemcodTool
            // 
            this.TxtReturnItemcodTool.BackColor = System.Drawing.Color.White;
            this.TxtReturnItemcodTool.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtReturnItemcodTool.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtReturnItemcodTool.Location = new System.Drawing.Point(422, 19);
            this.TxtReturnItemcodTool.Name = "TxtReturnItemcodTool";
            this.TxtReturnItemcodTool.ReadOnly = true;
            this.TxtReturnItemcodTool.Size = new System.Drawing.Size(136, 23);
            this.TxtReturnItemcodTool.TabIndex = 659;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(384, 102);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(114, 15);
            this.label1.TabIndex = 658;
            this.label1.Text = "Press F3 Row Insert";
            this.label1.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(241, 102);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(100, 15);
            this.label2.TabIndex = 657;
            this.label2.Text = "Press F2 Del Row";
            this.label2.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(100, 102);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(102, 15);
            this.label5.TabIndex = 656;
            this.label5.Text = "Press F1 For Help";
            this.label5.Visible = false;
            // 
            // LblLHeight
            // 
            this.LblLHeight.AutoSize = true;
            this.LblLHeight.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLHeight.Location = new System.Drawing.Point(356, 61);
            this.LblLHeight.Name = "LblLHeight";
            this.LblLHeight.Size = new System.Drawing.Size(95, 15);
            this.LblLHeight.TabIndex = 635;
            this.LblLHeight.Text = "OperationCode :";
            // 
            // TxtInOpCode
            // 
            this.TxtInOpCode.BackColor = System.Drawing.Color.White;
            this.TxtInOpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInOpCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInOpCode.Location = new System.Drawing.Point(453, 57);
            this.TxtInOpCode.Name = "TxtInOpCode";
            this.TxtInOpCode.ReadOnly = true;
            this.TxtInOpCode.Size = new System.Drawing.Size(105, 23);
            this.TxtInOpCode.TabIndex = 634;
            // 
            // FlxGrdAlterTool
            // 
            this.FlxGrdAlterTool.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.FlxGrdAlterTool.ColumnInfo = resources.GetString("FlxGrdAlterTool.ColumnInfo");
            this.FlxGrdAlterTool.Font = new System.Drawing.Font("Calibri", 9.75F);
            this.FlxGrdAlterTool.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdAlterTool.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdAlterTool.Location = new System.Drawing.Point(131, 124);
            this.FlxGrdAlterTool.Name = "FlxGrdAlterTool";
            this.FlxGrdAlterTool.Rows.Count = 2;
            this.FlxGrdAlterTool.Rows.DefaultSize = 22;
            this.FlxGrdAlterTool.Size = new System.Drawing.Size(427, 143);
            this.FlxGrdAlterTool.StyleInfo = resources.GetString("FlxGrdAlterTool.StyleInfo");
            this.FlxGrdAlterTool.TabIndex = 620;
            this.FlxGrdAlterTool.Tag = "";
            this.FlxGrdAlterTool.DoubleClick += new System.EventHandler(this.FlxGrdAlterTool_DoubleClick);
            this.FlxGrdAlterTool.Enter += new System.EventHandler(this.FlxGrdAlterTool_Enter);
            this.FlxGrdAlterTool.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxGrdAlterTool_KeyDown);
            this.FlxGrdAlterTool.Leave += new System.EventHandler(this.FlxGrdAlterTool_Leave);
            // 
            // BtnSCancel
            // 
            this.BtnSCancel.BackColor = System.Drawing.SystemColors.HotTrack;
            this.BtnSCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSCancel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSCancel.ForeColor = System.Drawing.Color.White;
            this.BtnSCancel.Location = new System.Drawing.Point(292, 273);
            this.BtnSCancel.Name = "BtnSCancel";
            this.BtnSCancel.Size = new System.Drawing.Size(80, 30);
            this.BtnSCancel.TabIndex = 609;
            this.BtnSCancel.Text = "&Cancel";
            this.BtnSCancel.UseVisualStyleBackColor = false;
            this.BtnSCancel.Click += new System.EventHandler(this.BtnSCancel_Click);
            // 
            // BtnSOk
            // 
            this.BtnSOk.BackColor = System.Drawing.SystemColors.HotTrack;
            this.BtnSOk.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSOk.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSOk.ForeColor = System.Drawing.Color.White;
            this.BtnSOk.Location = new System.Drawing.Point(212, 273);
            this.BtnSOk.Name = "BtnSOk";
            this.BtnSOk.Size = new System.Drawing.Size(80, 30);
            this.BtnSOk.TabIndex = 608;
            this.BtnSOk.Text = "&Ok";
            this.BtnSOk.UseVisualStyleBackColor = false;
            this.BtnSOk.Click += new System.EventHandler(this.BtnSOk_Click);
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.Location = new System.Drawing.Point(106, 57);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(70, 15);
            this.label15.TabIndex = 97;
            this.label15.Text = "Part Name :";
            // 
            // TxtInPartName
            // 
            this.TxtInPartName.BackColor = System.Drawing.Color.White;
            this.TxtInPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInPartName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInPartName.Location = new System.Drawing.Point(179, 53);
            this.TxtInPartName.Name = "TxtInPartName";
            this.TxtInPartName.ReadOnly = true;
            this.TxtInPartName.Size = new System.Drawing.Size(151, 23);
            this.TxtInPartName.TabIndex = 95;
            // 
            // label17
            // 
            this.label17.AutoSize = true;
            this.label17.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label17.Location = new System.Drawing.Point(122, 28);
            this.label17.Name = "label17";
            this.label17.Size = new System.Drawing.Size(54, 15);
            this.label17.TabIndex = 96;
            this.label17.Text = "Part No :";
            // 
            // TxtInPartNo
            // 
            this.TxtInPartNo.BackColor = System.Drawing.Color.White;
            this.TxtInPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInPartNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInPartNo.Location = new System.Drawing.Point(179, 24);
            this.TxtInPartNo.Name = "TxtInPartNo";
            this.TxtInPartNo.ReadOnly = true;
            this.TxtInPartNo.Size = new System.Drawing.Size(114, 23);
            this.TxtInPartNo.TabIndex = 94;
            // 
            // label18
            // 
            this.label18.AutoSize = true;
            this.label18.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label18.Location = new System.Drawing.Point(-587, 24);
            this.label18.Name = "label18";
            this.label18.Size = new System.Drawing.Size(96, 15);
            this.label18.TabIndex = 92;
            this.label18.Text = "Contact Person :";
            // 
            // textBox4
            // 
            this.textBox4.BackColor = System.Drawing.Color.White;
            this.textBox4.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.textBox4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBox4.Location = new System.Drawing.Point(-487, 20);
            this.textBox4.Name = "textBox4";
            this.textBox4.Size = new System.Drawing.Size(172, 23);
            this.textBox4.TabIndex = 90;
            // 
            // PanelItemList
            // 
            this.PanelItemList.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.PanelItemList.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.PanelItemList.Controls.Add(this.label13);
            this.PanelItemList.Controls.Add(this.TxtPartNo);
            this.PanelItemList.Controls.Add(this.FlxGrdAlterMachine);
            this.PanelItemList.Controls.Add(this.LblItemF3);
            this.PanelItemList.Controls.Add(this.LblItemF2Del);
            this.PanelItemList.Controls.Add(this.LblItemF1);
            this.PanelItemList.Controls.Add(this.label36);
            this.PanelItemList.Controls.Add(this.TxtOpCode);
            this.PanelItemList.Controls.Add(this.BtnICancel);
            this.PanelItemList.Controls.Add(this.BtnIOk);
            this.PanelItemList.Controls.Add(this.label39);
            this.PanelItemList.Controls.Add(this.TxtPartName);
            this.PanelItemList.Controls.Add(this.label41);
            this.PanelItemList.Controls.Add(this.TxtRetItemCode);
            this.PanelItemList.Controls.Add(this.label42);
            this.PanelItemList.Controls.Add(this.textBox15);
            this.PanelItemList.Location = new System.Drawing.Point(336, 20);
            this.PanelItemList.Name = "PanelItemList";
            this.PanelItemList.Size = new System.Drawing.Size(589, 383);
            this.PanelItemList.TabIndex = 655;
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.Location = new System.Drawing.Point(68, 12);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(54, 15);
            this.label13.TabIndex = 658;
            this.label13.Text = "Part No :";
            // 
            // TxtPartNo
            // 
            this.TxtPartNo.BackColor = System.Drawing.Color.White;
            this.TxtPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartNo.Location = new System.Drawing.Point(125, 8);
            this.TxtPartNo.Name = "TxtPartNo";
            this.TxtPartNo.ReadOnly = true;
            this.TxtPartNo.Size = new System.Drawing.Size(114, 23);
            this.TxtPartNo.TabIndex = 657;
            // 
            // FlxGrdAlterMachine
            // 
            this.FlxGrdAlterMachine.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.FlxGrdAlterMachine.AutoGenerateColumns = false;
            this.FlxGrdAlterMachine.BackColor = System.Drawing.Color.White;
            this.FlxGrdAlterMachine.ColumnInfo = resources.GetString("FlxGrdAlterMachine.ColumnInfo");
            this.FlxGrdAlterMachine.Font = new System.Drawing.Font("Calibri", 9.75F);
            this.FlxGrdAlterMachine.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxGrdAlterMachine.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdAlterMachine.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdAlterMachine.Location = new System.Drawing.Point(55, 142);
            this.FlxGrdAlterMachine.Name = "FlxGrdAlterMachine";
            this.FlxGrdAlterMachine.Rows.Count = 2;
            this.FlxGrdAlterMachine.Rows.DefaultSize = 20;
            this.FlxGrdAlterMachine.ShowCursor = true;
            this.FlxGrdAlterMachine.Size = new System.Drawing.Size(513, 182);
            this.FlxGrdAlterMachine.StyleInfo = resources.GetString("FlxGrdAlterMachine.StyleInfo");
            this.FlxGrdAlterMachine.TabIndex = 656;
            this.FlxGrdAlterMachine.Tag = "";
            this.FlxGrdAlterMachine.DoubleClick += new System.EventHandler(this.FlxGrdAlterMachine_DoubleClick);
            this.FlxGrdAlterMachine.Enter += new System.EventHandler(this.FlxGrdAlterMachine_Enter);
            this.FlxGrdAlterMachine.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxGrdAlterMachine_KeyDown);
            this.FlxGrdAlterMachine.Leave += new System.EventHandler(this.FlxGrdAlterMachine_Leave);
            // 
            // LblItemF3
            // 
            this.LblItemF3.AutoSize = true;
            this.LblItemF3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItemF3.ForeColor = System.Drawing.Color.Blue;
            this.LblItemF3.Location = new System.Drawing.Point(417, 124);
            this.LblItemF3.Name = "LblItemF3";
            this.LblItemF3.Size = new System.Drawing.Size(114, 15);
            this.LblItemF3.TabIndex = 655;
            this.LblItemF3.Text = "Press F3 Row Insert";
            this.LblItemF3.Visible = false;
            // 
            // LblItemF2Del
            // 
            this.LblItemF2Del.AutoSize = true;
            this.LblItemF2Del.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItemF2Del.ForeColor = System.Drawing.Color.Blue;
            this.LblItemF2Del.Location = new System.Drawing.Point(234, 123);
            this.LblItemF2Del.Name = "LblItemF2Del";
            this.LblItemF2Del.Size = new System.Drawing.Size(100, 15);
            this.LblItemF2Del.TabIndex = 654;
            this.LblItemF2Del.Text = "Press F2 Del Row";
            this.LblItemF2Del.Visible = false;
            // 
            // LblItemF1
            // 
            this.LblItemF1.AutoSize = true;
            this.LblItemF1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItemF1.ForeColor = System.Drawing.Color.Blue;
            this.LblItemF1.Location = new System.Drawing.Point(64, 124);
            this.LblItemF1.Name = "LblItemF1";
            this.LblItemF1.Size = new System.Drawing.Size(102, 15);
            this.LblItemF1.TabIndex = 101;
            this.LblItemF1.Text = "Press F1 For Help";
            this.LblItemF1.Visible = false;
            // 
            // label36
            // 
            this.label36.AutoSize = true;
            this.label36.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label36.Location = new System.Drawing.Point(375, 44);
            this.label36.Name = "label36";
            this.label36.Size = new System.Drawing.Size(98, 15);
            this.label36.TabIndex = 635;
            this.label36.Text = "Operation Code :";
            // 
            // TxtOpCode
            // 
            this.TxtOpCode.BackColor = System.Drawing.Color.White;
            this.TxtOpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOpCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOpCode.Location = new System.Drawing.Point(476, 40);
            this.TxtOpCode.Name = "TxtOpCode";
            this.TxtOpCode.ReadOnly = true;
            this.TxtOpCode.Size = new System.Drawing.Size(72, 23);
            this.TxtOpCode.TabIndex = 634;
            // 
            // BtnICancel
            // 
            this.BtnICancel.BackColor = System.Drawing.SystemColors.HotTrack;
            this.BtnICancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnICancel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnICancel.ForeColor = System.Drawing.Color.White;
            this.BtnICancel.Location = new System.Drawing.Point(289, 345);
            this.BtnICancel.Name = "BtnICancel";
            this.BtnICancel.Size = new System.Drawing.Size(80, 30);
            this.BtnICancel.TabIndex = 609;
            this.BtnICancel.Text = "&Cancel";
            this.BtnICancel.UseVisualStyleBackColor = false;
            this.BtnICancel.Click += new System.EventHandler(this.BtnICancel_Click);
            // 
            // BtnIOk
            // 
            this.BtnIOk.BackColor = System.Drawing.SystemColors.HotTrack;
            this.BtnIOk.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnIOk.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnIOk.ForeColor = System.Drawing.Color.White;
            this.BtnIOk.Location = new System.Drawing.Point(208, 345);
            this.BtnIOk.Name = "BtnIOk";
            this.BtnIOk.Size = new System.Drawing.Size(80, 30);
            this.BtnIOk.TabIndex = 608;
            this.BtnIOk.Text = "&Ok";
            this.BtnIOk.UseVisualStyleBackColor = false;
            this.BtnIOk.Click += new System.EventHandler(this.BtnIOk_Click);
            // 
            // label39
            // 
            this.label39.AutoSize = true;
            this.label39.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label39.Location = new System.Drawing.Point(52, 76);
            this.label39.Name = "label39";
            this.label39.Size = new System.Drawing.Size(70, 15);
            this.label39.TabIndex = 97;
            this.label39.Text = "Part Name :";
            // 
            // TxtPartName
            // 
            this.TxtPartName.BackColor = System.Drawing.Color.White;
            this.TxtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartName.Location = new System.Drawing.Point(125, 72);
            this.TxtPartName.Name = "TxtPartName";
            this.TxtPartName.ReadOnly = true;
            this.TxtPartName.Size = new System.Drawing.Size(274, 23);
            this.TxtPartName.TabIndex = 95;
            // 
            // label41
            // 
            this.label41.AutoSize = true;
            this.label41.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label41.Location = new System.Drawing.Point(16, 41);
            this.label41.Name = "label41";
            this.label41.Size = new System.Drawing.Size(106, 15);
            this.label41.TabIndex = 96;
            this.label41.Text = "Return Item Code :";
            // 
            // TxtRetItemCode
            // 
            this.TxtRetItemCode.BackColor = System.Drawing.Color.White;
            this.TxtRetItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRetItemCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRetItemCode.Location = new System.Drawing.Point(125, 37);
            this.TxtRetItemCode.Name = "TxtRetItemCode";
            this.TxtRetItemCode.ReadOnly = true;
            this.TxtRetItemCode.Size = new System.Drawing.Size(136, 23);
            this.TxtRetItemCode.TabIndex = 94;
            // 
            // label42
            // 
            this.label42.AutoSize = true;
            this.label42.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label42.Location = new System.Drawing.Point(-587, 24);
            this.label42.Name = "label42";
            this.label42.Size = new System.Drawing.Size(96, 15);
            this.label42.TabIndex = 92;
            this.label42.Text = "Contact Person :";
            // 
            // textBox15
            // 
            this.textBox15.BackColor = System.Drawing.Color.White;
            this.textBox15.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.textBox15.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBox15.Location = new System.Drawing.Point(-487, 20);
            this.textBox15.Name = "textBox15";
            this.textBox15.Size = new System.Drawing.Size(172, 23);
            this.textBox15.TabIndex = 90;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(225)))), ((int)(((byte)(235)))), ((int)(((byte)(250)))));
            this.Edit.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.TxtEPartNo);
            this.Edit.Controls.Add(this.label40);
            this.Edit.Controls.Add(this.FlxGrdEPartVsMachine);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1238, 449);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.SystemColors.HotTrack;
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(795, 9);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(90, 32);
            this.BtnShowAll.TabIndex = 23;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // TxtEPartNo
            // 
            this.TxtEPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEPartNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEPartNo.ForeColor = System.Drawing.SystemColors.WindowFrame;
            this.TxtEPartNo.Location = new System.Drawing.Point(431, 14);
            this.TxtEPartNo.Name = "TxtEPartNo";
            this.TxtEPartNo.Size = new System.Drawing.Size(166, 23);
            this.TxtEPartNo.TabIndex = 22;
            this.TxtEPartNo.TextChanged += new System.EventHandler(this.TxtEPartNo_TextChanged);
            this.TxtEPartNo.DoubleClick += new System.EventHandler(this.TxtEPartNo_DoubleClick);
            this.TxtEPartNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEPartNo_KeyDown);
            this.TxtEPartNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEPartNo_KeyPress);
            // 
            // label40
            // 
            this.label40.AutoSize = true;
            this.label40.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label40.Location = new System.Drawing.Point(373, 18);
            this.label40.Name = "label40";
            this.label40.Size = new System.Drawing.Size(54, 15);
            this.label40.TabIndex = 21;
            this.label40.Text = "Part No :";
            // 
            // FlxGrdEPartVsMachine
            // 
            this.FlxGrdEPartVsMachine.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.FlxGrdEPartVsMachine.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxGrdEPartVsMachine.ColumnInfo = resources.GetString("FlxGrdEPartVsMachine.ColumnInfo");
            this.FlxGrdEPartVsMachine.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold);
            this.FlxGrdEPartVsMachine.Location = new System.Drawing.Point(325, 60);
            this.FlxGrdEPartVsMachine.Name = "FlxGrdEPartVsMachine";
            this.FlxGrdEPartVsMachine.Rows.Count = 1;
            this.FlxGrdEPartVsMachine.Rows.DefaultSize = 22;
            this.FlxGrdEPartVsMachine.Size = new System.Drawing.Size(587, 347);
            this.FlxGrdEPartVsMachine.StyleInfo = resources.GetString("FlxGrdEPartVsMachine.StyleInfo");
            this.FlxGrdEPartVsMachine.TabIndex = 20;
            this.FlxGrdEPartVsMachine.Click += new System.EventHandler(this.FlxGrdEPartVsMachine_Click);
            // 
            // FrmPartVsMachineMapping
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(225)))), ((int)(((byte)(235)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1259, 476);
            this.Controls.Add(this.TbControl);
            this.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPartVsMachineMapping";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Part Vs Machine Mapping ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmPartVsMachineMapping_FormClosing);
            this.Load += new System.EventHandler(this.FrmPartVsMachineMapping_Load);
            this.TbControl.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.GrpMain.ResumeLayout(false);
            this.GrpMain.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdPartVsMcMap)).EndInit();
            this.PanelAlterTool.ResumeLayout(false);
            this.PanelAlterTool.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdAlterTool)).EndInit();
            this.PanelItemList.ResumeLayout(false);
            this.PanelItemList.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdAlterMachine)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdEPartVsMachine)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbControl;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.GroupBox GrpMain;
        private System.Windows.Forms.Label LblHelp2;
        private System.Windows.Forms.Label LblInsRow;
        private System.Windows.Forms.Label LblDelRow;
        private System.Windows.Forms.Label label20;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.TextBox TxtPreparedBy;
        private System.Windows.Forms.Label label46;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdPartVsMcMap;
        private System.Windows.Forms.Panel PanelItemList;
        private System.Windows.Forms.Label LblItemF3;
        private System.Windows.Forms.Label LblItemF2Del;
        private System.Windows.Forms.Label LblItemF1;
        private System.Windows.Forms.Label label36;
        private System.Windows.Forms.TextBox TxtOpCode;
        private System.Windows.Forms.Button BtnICancel;
        private System.Windows.Forms.Button BtnIOk;
        private System.Windows.Forms.Label label39;
        private System.Windows.Forms.TextBox TxtPartName;
        private System.Windows.Forms.Label label41;
        private System.Windows.Forms.TextBox TxtRetItemCode;
        private System.Windows.Forms.Label label42;
        private System.Windows.Forms.TextBox textBox15;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdAlterMachine;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TextBox TxtEPartNo;
        private System.Windows.Forms.Label label40;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdEPartVsMachine;
        private System.Windows.Forms.Panel PanelAlterTool;
        private System.Windows.Forms.Label LblLHeight;
        private System.Windows.Forms.TextBox TxtInOpCode;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdAlterTool;
        private System.Windows.Forms.Button BtnSCancel;
        private System.Windows.Forms.Button BtnSOk;
        private System.Windows.Forms.Label label15;
        private System.Windows.Forms.TextBox TxtInPartName;
        private System.Windows.Forms.Label label17;
        private System.Windows.Forms.TextBox TxtInPartNo;
        private System.Windows.Forms.Label label18;
        private System.Windows.Forms.TextBox textBox4;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.TextBox TxtCycleTime;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.TextBox TxtLine;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.TextBox TxtMajorSetting;
        private System.Windows.Forms.TextBox TxtMinorSetting;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.TextBox TxtManPower;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.TextBox TxtPartNo;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.TextBox TxtReturnItemcodTool;
    }
}