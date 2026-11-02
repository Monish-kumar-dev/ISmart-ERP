namespace SWOT_MFG
{
    partial class FrmCustItemMap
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCustItemMap));
            this.TbCtrlMacChkMap = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.TxtPartScode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.ChkMultiple = new System.Windows.Forms.CheckBox();
            this.lblhelp3 = new System.Windows.Forms.Label();
            this.lblhelp2 = new System.Windows.Forms.Label();
            this.LblRowInsert = new System.Windows.Forms.Label();
            this.lblrow = new System.Windows.Forms.Label();
            this.FlxGrdCustItemMap = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblS4 = new System.Windows.Forms.Label();
            this.LblMacName = new System.Windows.Forms.Label();
            this.LblMacCode = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.PnlSpecification = new System.Windows.Forms.Panel();
            this.label43 = new System.Windows.Forms.Label();
            this.label42 = new System.Windows.Forms.Label();
            this.BtnCancelSpec = new System.Windows.Forms.Button();
            this.BtnOkSpec = new System.Windows.Forms.Button();
            this.FlexSpecification = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtCategory = new System.Windows.Forms.TextBox();
            this.label41 = new System.Windows.Forms.Label();
            this.TxtPartCode1 = new System.Windows.Forms.TextBox();
            this.label37 = new System.Windows.Forms.Label();
            this.tabPage2 = new System.Windows.Forms.TabPage();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.BtnExport = new System.Windows.Forms.Button();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.LblSHelp2 = new System.Windows.Forms.Label();
            this.BtnGet = new System.Windows.Forms.Button();
            this.CmbPageSize = new System.Windows.Forms.ComboBox();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.Page = new System.Windows.Forms.Label();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnGo = new System.Windows.Forms.Button();
            this.TxtPageNo = new System.Windows.Forms.TextBox();
            this.lblPageDesc = new System.Windows.Forms.Label();
            this.SFlxGrdMacChkMap = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label5 = new System.Windows.Forms.Label();
            this.LblSMacNo = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TxtSCustCode = new System.Windows.Forms.TextBox();
            this.TbCtrlMacChkMap.SuspendLayout();
            this.Add.SuspendLayout();
            this.GrpAdd.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdCustItemMap)).BeginInit();
            this.PnlSpecification.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexSpecification)).BeginInit();
            this.tabPage2.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.SFlxGrdMacChkMap)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlMacChkMap
            // 
            this.TbCtrlMacChkMap.Controls.Add(this.Add);
            this.TbCtrlMacChkMap.Controls.Add(this.tabPage2);
            this.TbCtrlMacChkMap.Location = new System.Drawing.Point(3, 0);
            this.TbCtrlMacChkMap.Name = "TbCtrlMacChkMap";
            this.TbCtrlMacChkMap.SelectedIndex = 0;
            this.TbCtrlMacChkMap.Size = new System.Drawing.Size(1164, 493);
            this.TbCtrlMacChkMap.TabIndex = 1;
            this.TbCtrlMacChkMap.SelectedIndexChanged += new System.EventHandler(this.TbCtrlMacChkMap_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.GrpAdd);
            this.Add.Location = new System.Drawing.Point(4, 23);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1156, 466);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // GrpAdd
            // 
            this.GrpAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.GrpAdd.Controls.Add(this.TxtPartScode);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.ChkMultiple);
            this.GrpAdd.Controls.Add(this.lblhelp3);
            this.GrpAdd.Controls.Add(this.lblhelp2);
            this.GrpAdd.Controls.Add(this.LblRowInsert);
            this.GrpAdd.Controls.Add(this.lblrow);
            this.GrpAdd.Controls.Add(this.FlxGrdCustItemMap);
            this.GrpAdd.Controls.Add(this.LblS4);
            this.GrpAdd.Controls.Add(this.LblMacName);
            this.GrpAdd.Controls.Add(this.LblMacCode);
            this.GrpAdd.Controls.Add(this.LblS3);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.TxtCustName);
            this.GrpAdd.Controls.Add(this.TxtCustCode);
            this.GrpAdd.Controls.Add(this.PnlSpecification);
            this.GrpAdd.Location = new System.Drawing.Point(4, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(1146, 457);
            this.GrpAdd.TabIndex = 1;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Enter += new System.EventHandler(this.GrpAdd_Enter);
            // 
            // TxtPartScode
            // 
            this.TxtPartScode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartScode.Location = new System.Drawing.Point(953, 53);
            this.TxtPartScode.Name = "TxtPartScode";
            this.TxtPartScode.Size = new System.Drawing.Size(128, 22);
            this.TxtPartScode.TabIndex = 19753;
            this.TxtPartScode.Visible = false;
            this.TxtPartScode.TextChanged += new System.EventHandler(this.TxtPartScode_TextChanged);
            this.TxtPartScode.DoubleClick += new System.EventHandler(this.TxtPartScode_DoubleClick);
            this.TxtPartScode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartScode_KeyDown);
            this.TxtPartScode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartScode_KeyPress);
            this.TxtPartScode.Leave += new System.EventHandler(this.TxtPartScode_Leave);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(882, 57);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(64, 14);
            this.label1.TabIndex = 19752;
            this.label1.Text = "Part Code :";
            this.label1.Visible = false;
            // 
            // ChkMultiple
            // 
            this.ChkMultiple.AutoSize = true;
            this.ChkMultiple.Location = new System.Drawing.Point(422, 29);
            this.ChkMultiple.Name = "ChkMultiple";
            this.ChkMultiple.Size = new System.Drawing.Size(97, 18);
            this.ChkMultiple.TabIndex = 89;
            this.ChkMultiple.Text = "MultipleRate";
            this.ChkMultiple.UseVisualStyleBackColor = true;
            this.ChkMultiple.Visible = false;
            this.ChkMultiple.CheckedChanged += new System.EventHandler(this.ChkMultiple_CheckedChanged);
            // 
            // lblhelp3
            // 
            this.lblhelp3.AutoSize = true;
            this.lblhelp3.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp3.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp3.Location = new System.Drawing.Point(89, 65);
            this.lblhelp3.Name = "lblhelp3";
            this.lblhelp3.Size = new System.Drawing.Size(51, 14);
            this.lblhelp3.TabIndex = 88;
            this.lblhelp3.Text = "Press F1";
            this.lblhelp3.Visible = false;
            // 
            // lblhelp2
            // 
            this.lblhelp2.AutoSize = true;
            this.lblhelp2.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp2.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp2.Location = new System.Drawing.Point(289, 29);
            this.lblhelp2.Name = "lblhelp2";
            this.lblhelp2.Size = new System.Drawing.Size(51, 14);
            this.lblhelp2.TabIndex = 81;
            this.lblhelp2.Text = "Press F1";
            this.lblhelp2.Visible = false;
            // 
            // LblRowInsert
            // 
            this.LblRowInsert.AutoSize = true;
            this.LblRowInsert.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowInsert.ForeColor = System.Drawing.Color.Blue;
            this.LblRowInsert.Location = new System.Drawing.Point(393, 65);
            this.LblRowInsert.Name = "LblRowInsert";
            this.LblRowInsert.Size = new System.Drawing.Size(127, 14);
            this.LblRowInsert.TabIndex = 74;
            this.LblRowInsert.Text = "Press F3 To Insert Row";
            this.LblRowInsert.Visible = false;
            // 
            // lblrow
            // 
            this.lblrow.AutoSize = true;
            this.lblrow.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrow.ForeColor = System.Drawing.Color.Blue;
            this.lblrow.Location = new System.Drawing.Point(677, 66);
            this.lblrow.Name = "lblrow";
            this.lblrow.Size = new System.Drawing.Size(132, 14);
            this.lblrow.TabIndex = 75;
            this.lblrow.Text = "Press F2 To Delete Row";
            this.lblrow.Visible = false;
            // 
            // FlxGrdCustItemMap
            // 
            this.FlxGrdCustItemMap.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlxGrdCustItemMap.BackColor = System.Drawing.Color.LightGray;
            this.FlxGrdCustItemMap.ColumnInfo = resources.GetString("FlxGrdCustItemMap.ColumnInfo");
            this.FlxGrdCustItemMap.Font = new System.Drawing.Font("Calibri", 9F);
            this.FlxGrdCustItemMap.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdCustItemMap.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdCustItemMap.Location = new System.Drawing.Point(10, 81);
            this.FlxGrdCustItemMap.Name = "FlxGrdCustItemMap";
            this.FlxGrdCustItemMap.Rows.Count = 2;
            this.FlxGrdCustItemMap.Rows.DefaultSize = 21;
            this.FlxGrdCustItemMap.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlxGrdCustItemMap.ShowCursor = true;
            this.FlxGrdCustItemMap.Size = new System.Drawing.Size(1130, 326);
            this.FlxGrdCustItemMap.StyleInfo = resources.GetString("FlxGrdCustItemMap.StyleInfo");
            this.FlxGrdCustItemMap.TabIndex = 1;
            this.FlxGrdCustItemMap.Tag = "SSSOSOOOOOOO";
            this.FlxGrdCustItemMap.AfterEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxGrdCustItemMap_AfterEdit);
            this.FlxGrdCustItemMap.SetupEditor += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxGrdCustItemMap_SetupEditor);
            this.FlxGrdCustItemMap.Click += new System.EventHandler(this.FlxGrdCustItemMap_Click);
            this.FlxGrdCustItemMap.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxGrdCustItemMap_KeyDown);
            this.FlxGrdCustItemMap.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxGrdCustItemMap_KeyPress);
            this.FlxGrdCustItemMap.MouseDoubleClick += new System.Windows.Forms.MouseEventHandler(this.FlxGrdCustItemMap_MouseDoubleClick);
            // 
            // LblS4
            // 
            this.LblS4.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(659, 29);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(9, 10);
            this.LblS4.TabIndex = 15;
            this.LblS4.Text = "*";
            // 
            // LblMacName
            // 
            this.LblMacName.AutoSize = true;
            this.LblMacName.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMacName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblMacName.Location = new System.Drawing.Point(569, 28);
            this.LblMacName.Name = "LblMacName";
            this.LblMacName.Size = new System.Drawing.Size(99, 14);
            this.LblMacName.TabIndex = 13;
            this.LblMacName.Text = "Customer Name :";
            // 
            // LblMacCode
            // 
            this.LblMacCode.AutoSize = true;
            this.LblMacCode.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMacCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblMacCode.Location = new System.Drawing.Point(44, 28);
            this.LblMacCode.Name = "LblMacCode";
            this.LblMacCode.Size = new System.Drawing.Size(97, 14);
            this.LblMacCode.TabIndex = 10;
            this.LblMacCode.Text = "Customer Code  :";
            // 
            // LblS3
            // 
            this.LblS3.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(132, 29);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(9, 10);
            this.LblS3.TabIndex = 11;
            this.LblS3.Text = "*";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(888, 425);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(111, 14);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(354, 416);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(458, 416);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 3;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TxtCustName
            // 
            this.TxtCustName.BackColor = System.Drawing.Color.LightGray;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Enabled = false;
            this.TxtCustName.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustName.Location = new System.Drawing.Point(671, 24);
            this.TxtCustName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCustName.MaxLength = 50;
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.Size = new System.Drawing.Size(284, 22);
            this.TxtCustName.TabIndex = 14;
            this.TxtCustName.Tag = "S Customer Name";
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.BackColor = System.Drawing.Color.White;
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustCode.Location = new System.Drawing.Point(144, 24);
            this.TxtCustCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCustCode.MaxLength = 50;
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.ReadOnly = true;
            this.TxtCustCode.Size = new System.Drawing.Size(143, 22);
            this.TxtCustCode.TabIndex = 0;
            this.TxtCustCode.Tag = "S Customer Code";
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.TxtCustCode_DoubleClick);
            this.TxtCustCode.Enter += new System.EventHandler(this.TxtCustCode_Enter);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustCode_KeyPress);
            this.TxtCustCode.Leave += new System.EventHandler(this.TxtCustCode_Leave);
            // 
            // PnlSpecification
            // 
            this.PnlSpecification.Controls.Add(this.label43);
            this.PnlSpecification.Controls.Add(this.label42);
            this.PnlSpecification.Controls.Add(this.BtnCancelSpec);
            this.PnlSpecification.Controls.Add(this.BtnOkSpec);
            this.PnlSpecification.Controls.Add(this.FlexSpecification);
            this.PnlSpecification.Controls.Add(this.TxtCategory);
            this.PnlSpecification.Controls.Add(this.label41);
            this.PnlSpecification.Controls.Add(this.TxtPartCode1);
            this.PnlSpecification.Controls.Add(this.label37);
            this.PnlSpecification.Location = new System.Drawing.Point(252, 51);
            this.PnlSpecification.Name = "PnlSpecification";
            this.PnlSpecification.Size = new System.Drawing.Size(610, 355);
            this.PnlSpecification.TabIndex = 19751;
            this.PnlSpecification.Visible = false;
            // 
            // label43
            // 
            this.label43.AutoSize = true;
            this.label43.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label43.ForeColor = System.Drawing.Color.Blue;
            this.label43.Location = new System.Drawing.Point(416, 57);
            this.label43.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label43.Name = "label43";
            this.label43.Size = new System.Drawing.Size(139, 15);
            this.label43.TabIndex = 6752;
            this.label43.Text = "Press F2 To Delete Row";
            this.label43.Visible = false;
            // 
            // label42
            // 
            this.label42.AutoSize = true;
            this.label42.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label42.ForeColor = System.Drawing.Color.Blue;
            this.label42.Location = new System.Drawing.Point(211, 56);
            this.label42.Name = "label42";
            this.label42.Size = new System.Drawing.Size(133, 15);
            this.label42.TabIndex = 6751;
            this.label42.Text = "Press F3 To Insert Row";
            this.label42.Visible = false;
            // 
            // BtnCancelSpec
            // 
            this.BtnCancelSpec.BackColor = System.Drawing.Color.White;
            this.BtnCancelSpec.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancelSpec.BackgroundImage")));
            this.BtnCancelSpec.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancelSpec.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancelSpec.ForeColor = System.Drawing.Color.White;
            this.BtnCancelSpec.Location = new System.Drawing.Point(291, 323);
            this.BtnCancelSpec.Name = "BtnCancelSpec";
            this.BtnCancelSpec.Size = new System.Drawing.Size(75, 30);
            this.BtnCancelSpec.TabIndex = 6750;
            this.BtnCancelSpec.Text = "&Cancel";
            this.BtnCancelSpec.UseVisualStyleBackColor = false;
            this.BtnCancelSpec.Click += new System.EventHandler(this.BtnCancelSpec_Click);
            // 
            // BtnOkSpec
            // 
            this.BtnOkSpec.BackColor = System.Drawing.Color.White;
            this.BtnOkSpec.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnOkSpec.BackgroundImage")));
            this.BtnOkSpec.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnOkSpec.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnOkSpec.ForeColor = System.Drawing.Color.White;
            this.BtnOkSpec.Location = new System.Drawing.Point(214, 323);
            this.BtnOkSpec.Name = "BtnOkSpec";
            this.BtnOkSpec.Size = new System.Drawing.Size(75, 30);
            this.BtnOkSpec.TabIndex = 6749;
            this.BtnOkSpec.Text = "&OK";
            this.BtnOkSpec.UseVisualStyleBackColor = false;
            this.BtnOkSpec.Click += new System.EventHandler(this.BtnOkSpec_Click);
            // 
            // FlexSpecification
            // 
            this.FlexSpecification.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlexSpecification.BackColor = System.Drawing.Color.LightGray;
            this.FlexSpecification.ColumnInfo = resources.GetString("FlexSpecification.ColumnInfo");
            this.FlexSpecification.Font = new System.Drawing.Font("Calibri", 9F);
            this.FlexSpecification.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexSpecification.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexSpecification.Location = new System.Drawing.Point(31, 75);
            this.FlexSpecification.Name = "FlexSpecification";
            this.FlexSpecification.Rows.Count = 2;
            this.FlexSpecification.Rows.DefaultSize = 21;
            this.FlexSpecification.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlexSpecification.ShowCursor = true;
            this.FlexSpecification.Size = new System.Drawing.Size(544, 244);
            this.FlexSpecification.StyleInfo = resources.GetString("FlexSpecification.StyleInfo");
            this.FlexSpecification.TabIndex = 6748;
            this.FlexSpecification.Tag = "";
            this.FlexSpecification.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlexSpecification_KeyDown);
            // 
            // TxtCategory
            // 
            this.TxtCategory.BackColor = System.Drawing.Color.LightGray;
            this.TxtCategory.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCategory.Enabled = false;
            this.TxtCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCategory.Location = new System.Drawing.Point(374, 22);
            this.TxtCategory.Name = "TxtCategory";
            this.TxtCategory.ReadOnly = true;
            this.TxtCategory.Size = new System.Drawing.Size(172, 21);
            this.TxtCategory.TabIndex = 6747;
            this.TxtCategory.Tag = "";
            // 
            // label41
            // 
            this.label41.AutoSize = true;
            this.label41.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label41.ForeColor = System.Drawing.Color.Black;
            this.label41.Location = new System.Drawing.Point(303, 23);
            this.label41.Margin = new System.Windows.Forms.Padding(6, 0, 6, 0);
            this.label41.Name = "label41";
            this.label41.Size = new System.Drawing.Size(72, 15);
            this.label41.TabIndex = 6746;
            this.label41.Text = "Part Name :";
            // 
            // TxtPartCode1
            // 
            this.TxtPartCode1.BackColor = System.Drawing.Color.LightGray;
            this.TxtPartCode1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartCode1.Enabled = false;
            this.TxtPartCode1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartCode1.Location = new System.Drawing.Point(104, 19);
            this.TxtPartCode1.Name = "TxtPartCode1";
            this.TxtPartCode1.ReadOnly = true;
            this.TxtPartCode1.Size = new System.Drawing.Size(172, 21);
            this.TxtPartCode1.TabIndex = 6745;
            this.TxtPartCode1.Tag = "";
            // 
            // label37
            // 
            this.label37.AutoSize = true;
            this.label37.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label37.ForeColor = System.Drawing.Color.Black;
            this.label37.Location = new System.Drawing.Point(28, 23);
            this.label37.Margin = new System.Windows.Forms.Padding(6, 0, 6, 0);
            this.label37.Name = "label37";
            this.label37.Size = new System.Drawing.Size(67, 15);
            this.label37.TabIndex = 6744;
            this.label37.Text = "Part Code :";
            // 
            // tabPage2
            // 
            this.tabPage2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.tabPage2.Controls.Add(this.GrpEdit);
            this.tabPage2.Location = new System.Drawing.Point(4, 23);
            this.tabPage2.Name = "tabPage2";
            this.tabPage2.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage2.Size = new System.Drawing.Size(1156, 466);
            this.tabPage2.TabIndex = 1;
            this.tabPage2.Text = "Edit";
            // 
            // GrpEdit
            // 
            this.GrpEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.GrpEdit.Controls.Add(this.BtnExport);
            this.GrpEdit.Controls.Add(this.textBox1);
            this.GrpEdit.Controls.Add(this.LblSHelp2);
            this.GrpEdit.Controls.Add(this.BtnGet);
            this.GrpEdit.Controls.Add(this.CmbPageSize);
            this.GrpEdit.Controls.Add(this.groupBox1);
            this.GrpEdit.Controls.Add(this.SFlxGrdMacChkMap);
            this.GrpEdit.Controls.Add(this.label5);
            this.GrpEdit.Controls.Add(this.LblSMacNo);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.TxtSCustCode);
            this.GrpEdit.Location = new System.Drawing.Point(2, -3);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(1151, 466);
            this.GrpEdit.TabIndex = 9;
            this.GrpEdit.TabStop = false;
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(745, 13);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(100, 34);
            this.BtnExport.TabIndex = 32;
            this.BtnExport.Text = "Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // textBox1
            // 
            this.textBox1.BackColor = System.Drawing.Color.White;
            this.textBox1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.textBox1.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBox1.Location = new System.Drawing.Point(497, 421);
            this.textBox1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.textBox1.MaxLength = 50;
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(113, 22);
            this.textBox1.TabIndex = 31;
            this.textBox1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox1_KeyPress);
            this.textBox1.Validated += new System.EventHandler(this.textBox1_Validated);
            // 
            // LblSHelp2
            // 
            this.LblSHelp2.AutoSize = true;
            this.LblSHelp2.BackColor = System.Drawing.Color.Transparent;
            this.LblSHelp2.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSHelp2.ForeColor = System.Drawing.Color.Blue;
            this.LblSHelp2.Location = new System.Drawing.Point(387, 25);
            this.LblSHelp2.Name = "LblSHelp2";
            this.LblSHelp2.Size = new System.Drawing.Size(54, 14);
            this.LblSHelp2.TabIndex = 30;
            this.LblSHelp2.Text = "Press F1 ";
            this.LblSHelp2.Visible = false;
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(849, 14);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(100, 34);
            this.BtnGet.TabIndex = 10;
            this.BtnGet.Text = "Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // CmbPageSize
            // 
            this.CmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPageSize.FormattingEnabled = true;
            this.CmbPageSize.Items.AddRange(new object[] {
            "10",
            "25",
            "50",
            "75",
            "100"});
            this.CmbPageSize.Location = new System.Drawing.Point(852, 419);
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.Size = new System.Drawing.Size(49, 22);
            this.CmbPageSize.TabIndex = 20;
            this.CmbPageSize.SelectedIndexChanged += new System.EventHandler(this.CmbPageSize_SelectedIndexChanged);
            // 
            // groupBox1
            // 
            this.groupBox1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.groupBox1.Controls.Add(this.Page);
            this.groupBox1.Controls.Add(this.BtnPrevious);
            this.groupBox1.Controls.Add(this.BtnFirst);
            this.groupBox1.Controls.Add(this.BtnNext);
            this.groupBox1.Controls.Add(this.BtnLast);
            this.groupBox1.Controls.Add(this.BtnGo);
            this.groupBox1.Controls.Add(this.TxtPageNo);
            this.groupBox1.Controls.Add(this.lblPageDesc);
            this.groupBox1.Location = new System.Drawing.Point(82, 405);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(275, 48);
            this.groupBox1.TabIndex = 12;
            this.groupBox1.TabStop = false;
            // 
            // Page
            // 
            this.Page.AutoSize = true;
            this.Page.Location = new System.Drawing.Point(148, 20);
            this.Page.Name = "Page";
            this.Page.Size = new System.Drawing.Size(44, 14);
            this.Page.TabIndex = 18;
            this.Page.Text = "l           ";
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.Location = new System.Drawing.Point(4, 17);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(21, 19);
            this.BtnPrevious.TabIndex = 13;
            this.BtnPrevious.Text = "<<";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // BtnFirst
            // 
            this.BtnFirst.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnFirst.Location = new System.Drawing.Point(28, 17);
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.Size = new System.Drawing.Size(21, 19);
            this.BtnFirst.TabIndex = 14;
            this.BtnFirst.Text = "<";
            this.BtnFirst.UseVisualStyleBackColor = true;
            this.BtnFirst.Click += new System.EventHandler(this.BtnFirst_Click);
            // 
            // BtnNext
            // 
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.Location = new System.Drawing.Point(53, 17);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(21, 19);
            this.BtnNext.TabIndex = 15;
            this.BtnNext.Text = ">";
            this.BtnNext.UseVisualStyleBackColor = true;
            this.BtnNext.Click += new System.EventHandler(this.BtnNext_Click);
            // 
            // BtnLast
            // 
            this.BtnLast.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLast.Location = new System.Drawing.Point(79, 17);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(21, 19);
            this.BtnLast.TabIndex = 16;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnGo
            // 
            this.BtnGo.Location = new System.Drawing.Point(229, 16);
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.Size = new System.Drawing.Size(32, 21);
            this.BtnGo.TabIndex = 19;
            this.BtnGo.Text = "Go";
            this.BtnGo.UseVisualStyleBackColor = true;
            this.BtnGo.Click += new System.EventHandler(this.BtnGo_Click);
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPageNo.Location = new System.Drawing.Point(105, 18);
            this.TxtPageNo.MaxLength = 4;
            this.TxtPageNo.Multiline = true;
            this.TxtPageNo.Name = "TxtPageNo";
            this.TxtPageNo.Size = new System.Drawing.Size(40, 20);
            this.TxtPageNo.TabIndex = 17;
            this.TxtPageNo.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            this.TxtPageNo.TextChanged += new System.EventHandler(this.TxtPageNo_TextChanged);
            this.TxtPageNo.Enter += new System.EventHandler(this.TxtPageNo_Enter);
            this.TxtPageNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPageNo_KeyPress);
            this.TxtPageNo.Validated += new System.EventHandler(this.TxtPageNo_Validated);
            // 
            // lblPageDesc
            // 
            this.lblPageDesc.AutoSize = true;
            this.lblPageDesc.Location = new System.Drawing.Point(131, 6);
            this.lblPageDesc.Name = "lblPageDesc";
            this.lblPageDesc.Size = new System.Drawing.Size(0, 14);
            this.lblPageDesc.TabIndex = 14;
            // 
            // SFlxGrdMacChkMap
            // 
            this.SFlxGrdMacChkMap.AllowDelete = true;
            this.SFlxGrdMacChkMap.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.SFlxGrdMacChkMap.AllowEditing = false;
            this.SFlxGrdMacChkMap.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.SFlxGrdMacChkMap.AutoGenerateColumns = false;
            this.SFlxGrdMacChkMap.ColumnInfo = resources.GetString("SFlxGrdMacChkMap.ColumnInfo");
            this.SFlxGrdMacChkMap.Font = new System.Drawing.Font("Calibri", 9F);
            this.SFlxGrdMacChkMap.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.SFlxGrdMacChkMap.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.SFlxGrdMacChkMap.Location = new System.Drawing.Point(27, 55);
            this.SFlxGrdMacChkMap.Name = "SFlxGrdMacChkMap";
            this.SFlxGrdMacChkMap.Rows.Count = 2;
            this.SFlxGrdMacChkMap.Rows.DefaultSize = 21;
            this.SFlxGrdMacChkMap.Size = new System.Drawing.Size(1096, 344);
            this.SFlxGrdMacChkMap.StyleInfo = resources.GetString("SFlxGrdMacChkMap.StyleInfo");
            this.SFlxGrdMacChkMap.TabIndex = 11;
            this.SFlxGrdMacChkMap.TabStop = false;
            this.SFlxGrdMacChkMap.Click += new System.EventHandler(this.SFlxGrdMacChkMap_Click);
            this.SFlxGrdMacChkMap.MouseClick += new System.Windows.Forms.MouseEventHandler(this.SFlxGrdMacChkMap_MouseClick);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(785, 423);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(64, 14);
            this.label5.TabIndex = 18;
            this.label5.Text = "Page Size :";
            // 
            // LblSMacNo
            // 
            this.LblSMacNo.AutoSize = true;
            this.LblSMacNo.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSMacNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSMacNo.Location = new System.Drawing.Point(124, 24);
            this.LblSMacNo.Name = "LblSMacNo";
            this.LblSMacNo.Size = new System.Drawing.Size(94, 14);
            this.LblSMacNo.TabIndex = 5;
            this.LblSMacNo.Text = "Customer Code :";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(953, 14);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 11;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // TxtSCustCode
            // 
            this.TxtSCustCode.BackColor = System.Drawing.Color.White;
            this.TxtSCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSCustCode.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSCustCode.Location = new System.Drawing.Point(221, 20);
            this.TxtSCustCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSCustCode.MaxLength = 50;
            this.TxtSCustCode.Name = "TxtSCustCode";
            this.TxtSCustCode.Size = new System.Drawing.Size(160, 22);
            this.TxtSCustCode.TabIndex = 8;
            this.TxtSCustCode.DoubleClick += new System.EventHandler(this.TxtSCustCode_DoubleClick);
            this.TxtSCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSCustCode_KeyDown);
            this.TxtSCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSCustCode_KeyPress);
            // 
            // FrmCustItemMap
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 14F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1168, 496);
            this.Controls.Add(this.TbCtrlMacChkMap);
            this.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCustItemMap";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Customer Vs Item Mapping";
            this.Activated += new System.EventHandler(this.FrmCustItemMap_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCustItemMap_FormClosing);
            this.Load += new System.EventHandler(this.FrmCustItemMap_Load);
            this.TbCtrlMacChkMap.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdCustItemMap)).EndInit();
            this.PnlSpecification.ResumeLayout(false);
            this.PnlSpecification.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexSpecification)).EndInit();
            this.tabPage2.ResumeLayout(false);
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.SFlxGrdMacChkMap)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlMacChkMap;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage tabPage2;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.Label LblRowInsert;
        private System.Windows.Forms.Label lblrow;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdCustItemMap;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label LblMacName;
        private System.Windows.Forms.Label LblMacCode;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.ComboBox CmbPageSize;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label Page;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnGo;
        private System.Windows.Forms.TextBox TxtPageNo;
        private System.Windows.Forms.Label lblPageDesc;
        private C1.Win.C1FlexGrid.C1FlexGrid SFlxGrdMacChkMap;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label LblSMacNo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TextBox TxtSCustCode;
        private System.Windows.Forms.Label lblhelp2;
        private System.Windows.Forms.Label LblSHelp2;
        private System.Windows.Forms.Label lblhelp3;
        private System.Windows.Forms.TextBox textBox1;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.CheckBox ChkMultiple;
        private System.Windows.Forms.Panel PnlSpecification;
        private System.Windows.Forms.Label label43;
        private System.Windows.Forms.Label label42;
        private System.Windows.Forms.Button BtnCancelSpec;
        private System.Windows.Forms.Button BtnOkSpec;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexSpecification;
        private System.Windows.Forms.TextBox TxtCategory;
        private System.Windows.Forms.Label label41;
        private System.Windows.Forms.TextBox TxtPartCode1;
        private System.Windows.Forms.Label label37;
        private System.Windows.Forms.TextBox TxtPartScode;
        private System.Windows.Forms.Label label1;
    }
}