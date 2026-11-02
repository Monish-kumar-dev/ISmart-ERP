namespace SWOT_MFG
{
    partial class FrmContactReview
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmContactReview));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.pictureBox1 = new System.Windows.Forms.PictureBox();
            this.TxtQRev = new System.Windows.Forms.TextBox();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.lblhelp = new System.Windows.Forms.Label();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.TxtCustomerCode = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtwoNo = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxContactReview = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.TbCntrl = new System.Windows.Forms.TabControl();
            this.TbAdd = new System.Windows.Forms.TabPage();
            this.panel3 = new System.Windows.Forms.Panel();
            this.ChkAcceptand = new System.Windows.Forms.CheckBox();
            this.panel1 = new System.Windows.Forms.Panel();
            this.TbEdit = new System.Windows.Forms.TabPage();
            this.panel5 = new System.Windows.Forms.Panel();
            this.FlxContact = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.panel4 = new System.Windows.Forms.Panel();
            this.label5 = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TxtSWono = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.BtnMovedToApproval = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxContactReview)).BeginInit();
            this.TbCntrl.SuspendLayout();
            this.TbAdd.SuspendLayout();
            this.panel3.SuspendLayout();
            this.panel1.SuspendLayout();
            this.TbEdit.SuspendLayout();
            this.panel5.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxContact)).BeginInit();
            this.panel4.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Location = new System.Drawing.Point(532, 43);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(10, 15);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // pictureBox1
            // 
            this.pictureBox1.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom)));
            this.pictureBox1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.pictureBox1.Image = ((System.Drawing.Image)(resources.GetObject("pictureBox1.Image")));
            this.pictureBox1.Location = new System.Drawing.Point(460, 30);
            this.pictureBox1.Name = "pictureBox1";
            this.pictureBox1.Size = new System.Drawing.Size(33, 35);
            this.pictureBox1.TabIndex = 52;
            this.pictureBox1.TabStop = false;
            this.pictureBox1.Click += new System.EventHandler(this.pictureBox1_Click);
            // 
            // TxtQRev
            // 
            this.TxtQRev.Location = new System.Drawing.Point(588, 33);
            this.TxtQRev.Name = "TxtQRev";
            this.TxtQRev.Size = new System.Drawing.Size(83, 20);
            this.TxtQRev.TabIndex = 51;
            this.TxtQRev.Visible = false;
            // 
            // TxtLocName
            // 
            this.TxtLocName.Location = new System.Drawing.Point(193, 12);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.ReadOnly = true;
            this.TxtLocName.Size = new System.Drawing.Size(167, 20);
            this.TxtLocName.TabIndex = 50;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(366, 14);
            this.label3.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(53, 15);
            this.label3.TabIndex = 49;
            this.label3.Text = "Press F1";
            this.label3.Visible = false;
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.Location = new System.Drawing.Point(114, 12);
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.Size = new System.Drawing.Size(80, 20);
            this.TxtLocCode.TabIndex = 48;
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            this.TxtLocCode.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(49, 14);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(60, 15);
            this.label4.TabIndex = 47;
            this.label4.Text = "Location :";
            // 
            // lblhelp
            // 
            this.lblhelp.AutoSize = true;
            this.lblhelp.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lblhelp.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp.Location = new System.Drawing.Point(366, 40);
            this.lblhelp.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.lblhelp.Name = "lblhelp";
            this.lblhelp.Size = new System.Drawing.Size(53, 15);
            this.lblhelp.TabIndex = 46;
            this.lblhelp.Text = "Press F1";
            this.lblhelp.Visible = false;
            // 
            // TxtCustName
            // 
            this.TxtCustName.Location = new System.Drawing.Point(193, 63);
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.ReadOnly = true;
            this.TxtCustName.Size = new System.Drawing.Size(167, 20);
            this.TxtCustName.TabIndex = 4;
            // 
            // TxtCustomerCode
            // 
            this.TxtCustomerCode.Location = new System.Drawing.Point(114, 63);
            this.TxtCustomerCode.Name = "TxtCustomerCode";
            this.TxtCustomerCode.ReadOnly = true;
            this.TxtCustomerCode.Size = new System.Drawing.Size(80, 20);
            this.TxtCustomerCode.TabIndex = 3;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(11, 64);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(98, 15);
            this.label2.TabIndex = 2;
            this.label2.Text = "Customer Code :";
            // 
            // TxtwoNo
            // 
            this.TxtwoNo.Location = new System.Drawing.Point(114, 37);
            this.TxtwoNo.Name = "TxtwoNo";
            this.TxtwoNo.Size = new System.Drawing.Size(246, 20);
            this.TxtwoNo.TabIndex = 1;
            this.TxtwoNo.DoubleClick += new System.EventHandler(this.TxtwoNo_DoubleClick);
            this.TxtwoNo.Enter += new System.EventHandler(this.TxtwoNo_Enter);
            this.TxtwoNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtwoNo_KeyDown);
            this.TxtwoNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtwoNo_KeyPress);
            this.TxtwoNo.Leave += new System.EventHandler(this.TxtwoNo_Leave);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(18, 39);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(91, 15);
            this.label1.TabIndex = 0;
            this.label1.Text = "Sale Order No :";
            // 
            // groupBox2
            // 
            this.groupBox2.Location = new System.Drawing.Point(624, 145);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(10, 10);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FlxContactReview
            // 
            this.FlxContactReview.BackColor = System.Drawing.Color.Gainsboro;
            this.FlxContactReview.BackColorAlternate = System.Drawing.Color.LightGray;
            this.FlxContactReview.BackColorBkg = System.Drawing.Color.Silver;
            this.FlxContactReview.BackColorFixed = System.Drawing.Color.MidnightBlue;
            this.FlxContactReview.BackColorSel = System.Drawing.Color.CadetBlue;
            this.FlxContactReview.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxContactReview.Cols = 1;
            this.FlxContactReview.ColumnInfo = "1,1,0,0,0,95,Columns:";
            this.FlxContactReview.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxContactReview.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxContactReview.ForeColorFixed = System.Drawing.Color.White;
            this.FlxContactReview.ForeColorSel = System.Drawing.Color.White;
            this.FlxContactReview.GridColor = System.Drawing.Color.Black;
            this.FlxContactReview.GridColorFixed = System.Drawing.Color.Black;
            this.FlxContactReview.Location = new System.Drawing.Point(3, 102);
            this.FlxContactReview.Name = "FlxContactReview";
            this.FlxContactReview.NodeClosedPicture = null;
            this.FlxContactReview.NodeOpenPicture = null;
            this.FlxContactReview.OutlineCol = -1;
            this.FlxContactReview.ScrollBars = System.Windows.Forms.ScrollBars.None;
            this.FlxContactReview.Size = new System.Drawing.Size(705, 277);
            this.FlxContactReview.StyleInfo = resources.GetString("FlxContactReview.StyleInfo");
            this.FlxContactReview.TabIndex = 0;
            this.FlxContactReview.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom)));
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(349, 31);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(105, 46);
            this.BtnSubmit.TabIndex = 44;
            this.BtnSubmit.Text = "&Generate Work Order";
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
            this.BtnCancel.Location = new System.Drawing.Point(588, 31);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(105, 46);
            this.BtnCancel.TabIndex = 45;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Visible = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TbCntrl
            // 
            this.TbCntrl.Controls.Add(this.TbAdd);
            this.TbCntrl.Controls.Add(this.TbEdit);
            this.TbCntrl.Dock = System.Windows.Forms.DockStyle.Fill;
            this.TbCntrl.Location = new System.Drawing.Point(0, 0);
            this.TbCntrl.Name = "TbCntrl";
            this.TbCntrl.SelectedIndex = 0;
            this.TbCntrl.Size = new System.Drawing.Size(719, 508);
            this.TbCntrl.TabIndex = 47;
            this.TbCntrl.SelectedIndexChanged += new System.EventHandler(this.TbCntrl_SelectedIndexChanged);
            // 
            // TbAdd
            // 
            this.TbAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbAdd.Controls.Add(this.FlxContactReview);
            this.TbAdd.Controls.Add(this.panel3);
            this.TbAdd.Controls.Add(this.panel1);
            this.TbAdd.Controls.Add(this.groupBox1);
            this.TbAdd.Controls.Add(this.groupBox2);
            this.TbAdd.Location = new System.Drawing.Point(4, 22);
            this.TbAdd.Name = "TbAdd";
            this.TbAdd.Padding = new System.Windows.Forms.Padding(3);
            this.TbAdd.Size = new System.Drawing.Size(711, 482);
            this.TbAdd.TabIndex = 0;
            this.TbAdd.Text = "Add";
            // 
            // panel3
            // 
            this.panel3.Controls.Add(this.BtnMovedToApproval);
            this.panel3.Controls.Add(this.ChkAcceptand);
            this.panel3.Controls.Add(this.BtnSubmit);
            this.panel3.Controls.Add(this.BtnCancel);
            this.panel3.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.panel3.Location = new System.Drawing.Point(3, 379);
            this.panel3.Name = "panel3";
            this.panel3.Size = new System.Drawing.Size(705, 100);
            this.panel3.TabIndex = 48;
            // 
            // ChkAcceptand
            // 
            this.ChkAcceptand.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom)));
            this.ChkAcceptand.AutoSize = true;
            this.ChkAcceptand.Location = new System.Drawing.Point(292, 10);
            this.ChkAcceptand.Name = "ChkAcceptand";
            this.ChkAcceptand.Size = new System.Drawing.Size(125, 17);
            this.ChkAcceptand.TabIndex = 46;
            this.ChkAcceptand.Text = "Accept With Change";
            this.ChkAcceptand.UseVisualStyleBackColor = true;
            this.ChkAcceptand.Visible = false;
            this.ChkAcceptand.CheckedChanged += new System.EventHandler(this.ChkAcceptand_CheckedChanged);
            // 
            // panel1
            // 
            this.panel1.Controls.Add(this.pictureBox1);
            this.panel1.Controls.Add(this.label4);
            this.panel1.Controls.Add(this.TxtQRev);
            this.panel1.Controls.Add(this.label1);
            this.panel1.Controls.Add(this.TxtLocName);
            this.panel1.Controls.Add(this.TxtwoNo);
            this.panel1.Controls.Add(this.label3);
            this.panel1.Controls.Add(this.label2);
            this.panel1.Controls.Add(this.TxtLocCode);
            this.panel1.Controls.Add(this.TxtCustomerCode);
            this.panel1.Controls.Add(this.TxtCustName);
            this.panel1.Controls.Add(this.lblhelp);
            this.panel1.Dock = System.Windows.Forms.DockStyle.Top;
            this.panel1.Location = new System.Drawing.Point(3, 3);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(705, 99);
            this.panel1.TabIndex = 46;
            // 
            // TbEdit
            // 
            this.TbEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbEdit.Controls.Add(this.panel5);
            this.TbEdit.Controls.Add(this.panel4);
            this.TbEdit.Location = new System.Drawing.Point(4, 22);
            this.TbEdit.Name = "TbEdit";
            this.TbEdit.Padding = new System.Windows.Forms.Padding(3);
            this.TbEdit.Size = new System.Drawing.Size(711, 482);
            this.TbEdit.TabIndex = 1;
            this.TbEdit.Text = "Edit";
            // 
            // panel5
            // 
            this.panel5.Controls.Add(this.FlxContact);
            this.panel5.Dock = System.Windows.Forms.DockStyle.Fill;
            this.panel5.Location = new System.Drawing.Point(3, 55);
            this.panel5.Name = "panel5";
            this.panel5.Size = new System.Drawing.Size(705, 424);
            this.panel5.TabIndex = 19756;
            // 
            // FlxContact
            // 
            this.FlxContact.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Both;
            this.FlxContact.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlxContact.BackColor = System.Drawing.Color.Gainsboro;
            this.FlxContact.ColumnInfo = resources.GetString("FlxContact.ColumnInfo");
            this.FlxContact.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxContact.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxContact.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxContact.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxContact.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxContact.Location = new System.Drawing.Point(0, 0);
            this.FlxContact.Name = "FlxContact";
            this.FlxContact.Rows.Count = 2;
            this.FlxContact.Rows.DefaultSize = 20;
            this.FlxContact.Rows.MaxSize = 40;
            this.FlxContact.Rows.MinSize = 20;
            this.FlxContact.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlxContact.ShowCursor = true;
            this.FlxContact.Size = new System.Drawing.Size(705, 424);
            this.FlxContact.StyleInfo = resources.GetString("FlxContact.StyleInfo");
            this.FlxContact.TabIndex = 19750;
            this.FlxContact.Tag = "";
            this.FlxContact.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxContact_MouseClick);
            // 
            // panel4
            // 
            this.panel4.Controls.Add(this.label5);
            this.panel4.Controls.Add(this.BtnShowAll);
            this.panel4.Controls.Add(this.TxtSWono);
            this.panel4.Controls.Add(this.label6);
            this.panel4.Dock = System.Windows.Forms.DockStyle.Top;
            this.panel4.Location = new System.Drawing.Point(3, 3);
            this.panel4.Name = "panel4";
            this.panel4.Size = new System.Drawing.Size(705, 52);
            this.panel4.TabIndex = 19755;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(55, 14);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(47, 15);
            this.label5.TabIndex = 19751;
            this.label5.Text = "WoNo :";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(517, 5);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(87, 35);
            this.BtnShowAll.TabIndex = 19754;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // TxtSWono
            // 
            this.TxtSWono.Location = new System.Drawing.Point(107, 13);
            this.TxtSWono.Name = "TxtSWono";
            this.TxtSWono.Size = new System.Drawing.Size(246, 20);
            this.TxtSWono.TabIndex = 19752;
            this.TxtSWono.TextChanged += new System.EventHandler(this.TxtSWono_TextChanged);
            this.TxtSWono.DoubleClick += new System.EventHandler(this.TxtSWono_DoubleClick);
            this.TxtSWono.Enter += new System.EventHandler(this.TxtSWono_Enter);
            this.TxtSWono.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSWono_KeyDown);
            this.TxtSWono.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSWono_KeyPress);
            this.TxtSWono.Leave += new System.EventHandler(this.TxtSWono_Leave);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label6.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(357, 16);
            this.label6.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(53, 15);
            this.label6.TabIndex = 19753;
            this.label6.Text = "Press F1";
            this.label6.Visible = false;
            // 
            // BtnMovedToApproval
            // 
            this.BtnMovedToApproval.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom)));
            this.BtnMovedToApproval.BackColor = System.Drawing.Color.White;
            this.BtnMovedToApproval.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnMovedToApproval.BackgroundImage")));
            this.BtnMovedToApproval.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnMovedToApproval.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnMovedToApproval.ForeColor = System.Drawing.Color.White;
            this.BtnMovedToApproval.Location = new System.Drawing.Point(225, 31);
            this.BtnMovedToApproval.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnMovedToApproval.Name = "BtnMovedToApproval";
            this.BtnMovedToApproval.Size = new System.Drawing.Size(114, 46);
            this.BtnMovedToApproval.TabIndex = 49;
            this.BtnMovedToApproval.Text = "&Moved to Approval";
            this.BtnMovedToApproval.UseVisualStyleBackColor = false;
            this.BtnMovedToApproval.Visible = false;
            this.BtnMovedToApproval.Click += new System.EventHandler(this.BtnMovedToApproval_Click);
            // 
            // FrmContactReview
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(719, 508);
            this.Controls.Add(this.TbCntrl);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmContactReview";
            this.Text = "Contract Review";
            this.Load += new System.EventHandler(this.FrmContactReview_Load);
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxContactReview)).EndInit();
            this.TbCntrl.ResumeLayout(false);
            this.TbAdd.ResumeLayout(false);
            this.panel3.ResumeLayout(false);
            this.panel3.PerformLayout();
            this.panel1.ResumeLayout(false);
            this.panel1.PerformLayout();
            this.TbEdit.ResumeLayout(false);
            this.panel5.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxContact)).EndInit();
            this.panel4.ResumeLayout(false);
            this.panel4.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtwoNo;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.TextBox TxtCustomerCode;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxContactReview;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label lblhelp;
        private System.Windows.Forms.TabControl TbCntrl;
        private System.Windows.Forms.TabPage TbAdd;
        private System.Windows.Forms.TabPage TbEdit;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.TextBox TxtQRev;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxContact;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtSWono;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.PictureBox pictureBox1;
        private System.Windows.Forms.Panel panel3;
        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.Panel panel5;
        private System.Windows.Forms.Panel panel4;
        private System.Windows.Forms.CheckBox ChkAcceptand;
        private System.Windows.Forms.Button BtnMovedToApproval;
    }
}