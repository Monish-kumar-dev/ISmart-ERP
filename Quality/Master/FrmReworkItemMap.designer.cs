namespace SWOT_MFG
{
    partial class FrmReworkItemMap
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmReworkItemMap));
            this.TbCtrlMacChkMap = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.txtReworkName = new System.Windows.Forms.TextBox();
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
            this.TxtReworkCode = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.tabPage2 = new System.Windows.Forms.TabPage();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.BtnExport = new System.Windows.Forms.Button();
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
            this.TxtSItemCode = new System.Windows.Forms.TextBox();
            this.TbCtrlMacChkMap.SuspendLayout();
            this.Add.SuspendLayout();
            this.GrpAdd.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdCustItemMap)).BeginInit();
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
            this.TbCtrlMacChkMap.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlMacChkMap.Location = new System.Drawing.Point(3, 0);
            this.TbCtrlMacChkMap.Name = "TbCtrlMacChkMap";
            this.TbCtrlMacChkMap.SelectedIndex = 0;
            this.TbCtrlMacChkMap.Size = new System.Drawing.Size(1072, 528);
            this.TbCtrlMacChkMap.TabIndex = 1;
            this.TbCtrlMacChkMap.SelectedIndexChanged += new System.EventHandler(this.TbCtrlMacChkMap_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.GrpAdd);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1064, 500);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // GrpAdd
            // 
            this.GrpAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.txtReworkName);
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
            this.GrpAdd.Controls.Add(this.TxtReworkCode);
            this.GrpAdd.Controls.Add(this.TxtItemCode);
            this.GrpAdd.Location = new System.Drawing.Point(5, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(1053, 490);
            this.GrpAdd.TabIndex = 1;
            this.GrpAdd.TabStop = false;
            // 
            // label1
            // 
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(863, 31);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(10, 11);
            this.label1.TabIndex = 91;
            this.label1.Text = "*";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(464, 28);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(92, 15);
            this.label2.TabIndex = 89;
            this.label2.Text = "Rework Name :";
            // 
            // txtReworkName
            // 
            this.txtReworkName.BackColor = System.Drawing.Color.White;
            this.txtReworkName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtReworkName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtReworkName.Location = new System.Drawing.Point(563, 26);
            this.txtReworkName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtReworkName.Name = "txtReworkName";
            this.txtReworkName.Size = new System.Drawing.Size(281, 21);
            this.txtReworkName.TabIndex = 90;
            this.txtReworkName.Tag = "S Rework Name";
            // 
            // lblhelp3
            // 
            this.lblhelp3.AutoSize = true;
            this.lblhelp3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp3.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp3.Location = new System.Drawing.Point(117, 74);
            this.lblhelp3.Name = "lblhelp3";
            this.lblhelp3.Size = new System.Drawing.Size(55, 15);
            this.lblhelp3.TabIndex = 88;
            this.lblhelp3.Text = "Press F1";
            this.lblhelp3.Visible = false;
            // 
            // lblhelp2
            // 
            this.lblhelp2.AutoSize = true;
            this.lblhelp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp2.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp2.Location = new System.Drawing.Point(31, 16);
            this.lblhelp2.Name = "lblhelp2";
            this.lblhelp2.Size = new System.Drawing.Size(55, 15);
            this.lblhelp2.TabIndex = 81;
            this.lblhelp2.Text = "Press F1";
            this.lblhelp2.Visible = false;
            // 
            // LblRowInsert
            // 
            this.LblRowInsert.AutoSize = true;
            this.LblRowInsert.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowInsert.ForeColor = System.Drawing.Color.Blue;
            this.LblRowInsert.Location = new System.Drawing.Point(354, 74);
            this.LblRowInsert.Name = "LblRowInsert";
            this.LblRowInsert.Size = new System.Drawing.Size(133, 15);
            this.LblRowInsert.TabIndex = 74;
            this.LblRowInsert.Text = "Press F3 To Insert Row";
            this.LblRowInsert.Visible = false;
            // 
            // lblrow
            // 
            this.lblrow.AutoSize = true;
            this.lblrow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrow.ForeColor = System.Drawing.Color.Blue;
            this.lblrow.Location = new System.Drawing.Point(689, 74);
            this.lblrow.Name = "lblrow";
            this.lblrow.Size = new System.Drawing.Size(139, 15);
            this.lblrow.TabIndex = 75;
            this.lblrow.Text = "Press F2 To Delete Row";
            this.lblrow.Visible = false;
            // 
            // FlxGrdCustItemMap
            // 
            this.FlxGrdCustItemMap.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlxGrdCustItemMap.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxGrdCustItemMap.ColumnInfo = resources.GetString("FlxGrdCustItemMap.ColumnInfo");
            this.FlxGrdCustItemMap.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxGrdCustItemMap.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdCustItemMap.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdCustItemMap.Location = new System.Drawing.Point(7, 99);
            this.FlxGrdCustItemMap.Name = "FlxGrdCustItemMap";
            this.FlxGrdCustItemMap.Rows.Count = 2;
            this.FlxGrdCustItemMap.Rows.DefaultSize = 20;
            this.FlxGrdCustItemMap.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlxGrdCustItemMap.ShowCursor = true;
            this.FlxGrdCustItemMap.Size = new System.Drawing.Size(1037, 342);
            this.FlxGrdCustItemMap.TabIndex = 1;
            this.FlxGrdCustItemMap.Tag = "SSOOOSOOOOOOO";
            this.FlxGrdCustItemMap.Click += new System.EventHandler(this.FlxGrdCustItemMap_Click);
            this.FlxGrdCustItemMap.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxGrdCustItemMap_KeyDown);
            this.FlxGrdCustItemMap.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxGrdCustItemMap_KeyPress);
            this.FlxGrdCustItemMap.MouseDoubleClick += new System.Windows.Forms.MouseEventHandler(this.FlxGrdCustItemMap_MouseDoubleClick);
            // 
            // LblS4
            // 
            this.LblS4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(384, 32);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(10, 11);
            this.LblS4.TabIndex = 15;
            this.LblS4.Text = "*";
            // 
            // LblMacName
            // 
            this.LblMacName.AutoSize = true;
            this.LblMacName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMacName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblMacName.Location = new System.Drawing.Point(138, 28);
            this.LblMacName.Name = "LblMacName";
            this.LblMacName.Size = new System.Drawing.Size(87, 15);
            this.LblMacName.TabIndex = 13;
            this.LblMacName.Text = "Rework Code :";
            // 
            // LblMacCode
            // 
            this.LblMacCode.AutoSize = true;
            this.LblMacCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMacCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblMacCode.Location = new System.Drawing.Point(153, 235);
            this.LblMacCode.Name = "LblMacCode";
            this.LblMacCode.Size = new System.Drawing.Size(72, 15);
            this.LblMacCode.TabIndex = 10;
            this.LblMacCode.Text = "Item Code  :";
            this.LblMacCode.Visible = false;
            // 
            // LblS3
            // 
            this.LblS3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(262, 238);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(10, 11);
            this.LblS3.TabIndex = 11;
            this.LblS3.Text = "*";
            this.LblS3.Visible = false;
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(913, 455);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(407, 446);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(117, 36);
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
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(528, 446);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(117, 36);
            this.BtnCancel.TabIndex = 3;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TxtReworkCode
            // 
            this.TxtReworkCode.BackColor = System.Drawing.Color.White;
            this.TxtReworkCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtReworkCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtReworkCode.Location = new System.Drawing.Point(229, 26);
            this.TxtReworkCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtReworkCode.Name = "TxtReworkCode";
            this.TxtReworkCode.Size = new System.Drawing.Size(143, 21);
            this.TxtReworkCode.TabIndex = 14;
            this.TxtReworkCode.Tag = "S Rework Code";
            this.TxtReworkCode.Leave += new System.EventHandler(this.TxtCustName_Leave);
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(228, 232);
            this.TxtItemCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtItemCode.MaxLength = 50;
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(54, 21);
            this.TxtItemCode.TabIndex = 0;
            this.TxtItemCode.Tag = "";
            this.TxtItemCode.Visible = false;
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtCustCode_DoubleClick);
            this.TxtItemCode.Enter += new System.EventHandler(this.TxtCustCode_Enter);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustCode_KeyPress);
            this.TxtItemCode.Leave += new System.EventHandler(this.TxtCustCode_Leave);
            // 
            // tabPage2
            // 
            this.tabPage2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.tabPage2.Controls.Add(this.GrpEdit);
            this.tabPage2.Location = new System.Drawing.Point(4, 24);
            this.tabPage2.Name = "tabPage2";
            this.tabPage2.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage2.Size = new System.Drawing.Size(1064, 500);
            this.tabPage2.TabIndex = 1;
            this.tabPage2.Text = "Edit";
            // 
            // GrpEdit
            // 
            this.GrpEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.GrpEdit.Controls.Add(this.BtnExport);
            this.GrpEdit.Controls.Add(this.LblSHelp2);
            this.GrpEdit.Controls.Add(this.BtnGet);
            this.GrpEdit.Controls.Add(this.CmbPageSize);
            this.GrpEdit.Controls.Add(this.groupBox1);
            this.GrpEdit.Controls.Add(this.SFlxGrdMacChkMap);
            this.GrpEdit.Controls.Add(this.label5);
            this.GrpEdit.Controls.Add(this.LblSMacNo);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.TxtSItemCode);
            this.GrpEdit.Location = new System.Drawing.Point(4, -2);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(1054, 499);
            this.GrpEdit.TabIndex = 9;
            this.GrpEdit.TabStop = false;
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold);
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(604, 14);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(100, 36);
            this.BtnExport.TabIndex = 32;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // LblSHelp2
            // 
            this.LblSHelp2.AutoSize = true;
            this.LblSHelp2.BackColor = System.Drawing.Color.Transparent;
            this.LblSHelp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblSHelp2.ForeColor = System.Drawing.Color.Blue;
            this.LblSHelp2.Location = new System.Drawing.Point(422, 27);
            this.LblSHelp2.Name = "LblSHelp2";
            this.LblSHelp2.Size = new System.Drawing.Size(58, 15);
            this.LblSHelp2.TabIndex = 30;
            this.LblSHelp2.Text = "Press F1 ";
            this.LblSHelp2.Visible = false;
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold);
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(709, 15);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(100, 36);
            this.BtnGet.TabIndex = 10;
            this.BtnGet.Text = "&Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // CmbPageSize
            // 
            this.CmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPageSize.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.CmbPageSize.FormattingEnabled = true;
            this.CmbPageSize.Items.AddRange(new object[] {
            "10",
            "25",
            "50",
            "75",
            "100"});
            this.CmbPageSize.Location = new System.Drawing.Point(820, 449);
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.Size = new System.Drawing.Size(56, 23);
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
            this.groupBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.groupBox1.Location = new System.Drawing.Point(202, 434);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(321, 51);
            this.groupBox1.TabIndex = 12;
            this.groupBox1.TabStop = false;
            // 
            // Page
            // 
            this.Page.AutoSize = true;
            this.Page.Location = new System.Drawing.Point(173, 21);
            this.Page.Name = "Page";
            this.Page.Size = new System.Drawing.Size(43, 15);
            this.Page.TabIndex = 18;
            this.Page.Text = "l           ";
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.Location = new System.Drawing.Point(5, 18);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(24, 20);
            this.BtnPrevious.TabIndex = 13;
            this.BtnPrevious.Text = "<<";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // BtnFirst
            // 
            this.BtnFirst.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnFirst.Location = new System.Drawing.Point(33, 18);
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.Size = new System.Drawing.Size(24, 20);
            this.BtnFirst.TabIndex = 14;
            this.BtnFirst.Text = "<";
            this.BtnFirst.UseVisualStyleBackColor = true;
            this.BtnFirst.Click += new System.EventHandler(this.BtnFirst_Click);
            // 
            // BtnNext
            // 
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.Location = new System.Drawing.Point(62, 18);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(24, 20);
            this.BtnNext.TabIndex = 15;
            this.BtnNext.Text = ">";
            this.BtnNext.UseVisualStyleBackColor = true;
            this.BtnNext.Click += new System.EventHandler(this.BtnNext_Click);
            // 
            // BtnLast
            // 
            this.BtnLast.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLast.Location = new System.Drawing.Point(92, 18);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(24, 20);
            this.BtnLast.TabIndex = 16;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnGo
            // 
            this.BtnGo.Location = new System.Drawing.Point(267, 17);
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.Size = new System.Drawing.Size(37, 22);
            this.BtnGo.TabIndex = 19;
            this.BtnGo.Text = "Go";
            this.BtnGo.UseVisualStyleBackColor = true;
            this.BtnGo.Click += new System.EventHandler(this.BtnGo_Click);
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPageNo.Location = new System.Drawing.Point(122, 19);
            this.TxtPageNo.MaxLength = 4;
            this.TxtPageNo.Multiline = true;
            this.TxtPageNo.Name = "TxtPageNo";
            this.TxtPageNo.Size = new System.Drawing.Size(46, 21);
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
            this.lblPageDesc.Location = new System.Drawing.Point(153, 6);
            this.lblPageDesc.Name = "lblPageDesc";
            this.lblPageDesc.Size = new System.Drawing.Size(0, 15);
            this.lblPageDesc.TabIndex = 14;
            // 
            // SFlxGrdMacChkMap
            // 
            this.SFlxGrdMacChkMap.AllowDelete = true;
            this.SFlxGrdMacChkMap.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.SFlxGrdMacChkMap.AllowEditing = false;
            this.SFlxGrdMacChkMap.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.SFlxGrdMacChkMap.ColumnInfo = resources.GetString("SFlxGrdMacChkMap.ColumnInfo");
            this.SFlxGrdMacChkMap.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.SFlxGrdMacChkMap.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.SFlxGrdMacChkMap.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.SFlxGrdMacChkMap.Location = new System.Drawing.Point(6, 57);
            this.SFlxGrdMacChkMap.Name = "SFlxGrdMacChkMap";
            this.SFlxGrdMacChkMap.Rows.Count = 2;
            this.SFlxGrdMacChkMap.Rows.DefaultSize = 20;
            this.SFlxGrdMacChkMap.Size = new System.Drawing.Size(1017, 373);
            this.SFlxGrdMacChkMap.StyleInfo = resources.GetString("SFlxGrdMacChkMap.StyleInfo");
            this.SFlxGrdMacChkMap.TabIndex = 11;
            this.SFlxGrdMacChkMap.TabStop = false;
            this.SFlxGrdMacChkMap.Click += new System.EventHandler(this.SFlxGrdMacChkMap_Click);
            this.SFlxGrdMacChkMap.MouseClick += new System.Windows.Forms.MouseEventHandler(this.SFlxGrdMacChkMap_MouseClick);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label5.Location = new System.Drawing.Point(745, 453);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(69, 15);
            this.label5.TabIndex = 18;
            this.label5.Text = "Page Size :";
            // 
            // LblSMacNo
            // 
            this.LblSMacNo.AutoSize = true;
            this.LblSMacNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblSMacNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSMacNo.Location = new System.Drawing.Point(126, 23);
            this.LblSMacNo.Name = "LblSMacNo";
            this.LblSMacNo.Size = new System.Drawing.Size(87, 15);
            this.LblSMacNo.TabIndex = 5;
            this.LblSMacNo.Text = "Rework Code :";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold);
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(814, 15);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 36);
            this.BtnShowAll.TabIndex = 11;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // TxtSItemCode
            // 
            this.TxtSItemCode.BackColor = System.Drawing.Color.White;
            this.TxtSItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtSItemCode.Location = new System.Drawing.Point(229, 21);
            this.TxtSItemCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSItemCode.Name = "TxtSItemCode";
            this.TxtSItemCode.Size = new System.Drawing.Size(186, 21);
            this.TxtSItemCode.TabIndex = 8;
            this.TxtSItemCode.DoubleClick += new System.EventHandler(this.TxtSCustCode_DoubleClick);
            this.TxtSItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSCustCode_KeyDown);
            this.TxtSItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSCustCode_KeyPress);
            // 
            // FrmReworkItemMap
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1081, 531);
            this.Controls.Add(this.TbCtrlMacChkMap);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmReworkItemMap";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Rework Item Mapping";
            this.Activated += new System.EventHandler(this.FrmCustItemMap_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCustItemMap_FormClosing);
            this.Load += new System.EventHandler(this.FrmCustItemMap_Load);
            this.TbCtrlMacChkMap.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdCustItemMap)).EndInit();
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
        private System.Windows.Forms.TextBox TxtReworkCode;
        private System.Windows.Forms.TextBox TxtItemCode;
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
        private System.Windows.Forms.TextBox TxtSItemCode;
        private System.Windows.Forms.Label lblhelp2;
        private System.Windows.Forms.Label LblSHelp2;
        private System.Windows.Forms.Label lblhelp3;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox txtReworkName;
    }
}