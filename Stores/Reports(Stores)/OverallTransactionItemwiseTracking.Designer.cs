namespace SWOT_MFG
{
    partial class OverallTransactionItemwiseTracking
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(OverallTransactionItemwiseTracking));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.LblLocCode = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.LblHp4 = new System.Windows.Forms.Label();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.TxtMain = new System.Windows.Forms.TextBox();
            this.LblMain = new System.Windows.Forms.Label();
            this.TxtSub = new System.Windows.Forms.TextBox();
            this.LblSub = new System.Windows.Forms.Label();
            this.GridItemTransOld = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblHp3 = new System.Windows.Forms.Label();
            this.Lblhp1 = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.ChkCumulative = new System.Windows.Forms.CheckBox();
            this.ChkDatewise = new System.Windows.Forms.CheckBox();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.progressBar1 = new System.Windows.Forms.ProgressBar();
            this.ChkCat = new System.Windows.Forms.CheckBox();
            this.ChkListMainGroup = new System.Windows.Forms.CheckedListBox();
            this.label1 = new System.Windows.Forms.Label();
            this.button2 = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GrdSummary = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GridOverallTransactionItemwiseTracking = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.GridItemTransOld)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GridOverallTransactionItemwiseTracking)).BeginInit();
            this.SuspendLayout();
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(55, 56);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(74, 15);
            this.label6.TabIndex = 28;
            this.label6.Text = "Item Name :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(133, 55);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(202, 21);
            this.TxtItemName.TabIndex = 10;
            this.TxtItemName.Tag = "S Item Code";
            this.TxtItemName.TextChanged += new System.EventHandler(this.TxtItemName_TextChanged);
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick_1);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter_1);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown_1);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress_1);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave_1);
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(337, 121);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(46, 21);
            this.TxtItemCode.TabIndex = 202;
            this.TxtItemCode.Tag = "S Item Code";
            this.TxtItemCode.Visible = false;
            // 
            // LblLocCode
            // 
            this.LblLocCode.AutoSize = true;
            this.LblLocCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblLocCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocCode.ForeColor = System.Drawing.Color.Black;
            this.LblLocCode.Location = new System.Drawing.Point(37, 26);
            this.LblLocCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocCode.Name = "LblLocCode";
            this.LblLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocCode.Size = new System.Drawing.Size(92, 15);
            this.LblLocCode.TabIndex = 205;
            this.LblLocCode.Text = "Location Code :";
            this.LblLocCode.Visible = false;
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.Color.White;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocCode.Location = new System.Drawing.Point(133, 24);
            this.TxtLocCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocCode.MaxLength = 100;
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.ReadOnly = true;
            this.TxtLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocCode.Size = new System.Drawing.Size(81, 21);
            this.TxtLocCode.TabIndex = 204;
            this.TxtLocCode.TabStop = false;
            this.TxtLocCode.Tag = "S Location Code";
            this.TxtLocCode.Visible = false;
            this.TxtLocCode.TextChanged += new System.EventHandler(this.TxtLocCode_TextChanged);
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            this.TxtLocCode.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            // 
            // LblHp4
            // 
            this.LblHp4.AutoSize = true;
            this.LblHp4.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp4.ForeColor = System.Drawing.Color.Blue;
            this.LblHp4.Location = new System.Drawing.Point(340, 26);
            this.LblHp4.Name = "LblHp4";
            this.LblHp4.Size = new System.Drawing.Size(105, 15);
            this.LblHp4.TabIndex = 206;
            this.LblHp4.Text = "Press F1 For Help";
            this.LblHp4.Visible = false;
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.White;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocName.Location = new System.Drawing.Point(213, 24);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.ReadOnly = true;
            this.TxtLocName.Size = new System.Drawing.Size(124, 21);
            this.TxtLocName.TabIndex = 210;
            this.TxtLocName.Tag = "S Item Code";
            this.TxtLocName.Visible = false;
            // 
            // TxtMain
            // 
            this.TxtMain.BackColor = System.Drawing.Color.White;
            this.TxtMain.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMain.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMain.Location = new System.Drawing.Point(130, 131);
            this.TxtMain.Name = "TxtMain";
            this.TxtMain.ReadOnly = true;
            this.TxtMain.Size = new System.Drawing.Size(201, 21);
            this.TxtMain.TabIndex = 216;
            this.TxtMain.Tag = "S Item Code";
            this.TxtMain.Visible = false;
            this.TxtMain.TextChanged += new System.EventHandler(this.TxtMain_TextChanged);
            this.TxtMain.DoubleClick += new System.EventHandler(this.TxtMain_DoubleClick);
            this.TxtMain.Enter += new System.EventHandler(this.TxtMain_Enter);
            this.TxtMain.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMain_KeyDown);
            this.TxtMain.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMain_KeyPress);
            this.TxtMain.Leave += new System.EventHandler(this.TxtMain_Leave);
            // 
            // LblMain
            // 
            this.LblMain.AutoSize = true;
            this.LblMain.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblMain.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMain.Location = new System.Drawing.Point(-112, 37);
            this.LblMain.Name = "LblMain";
            this.LblMain.Size = new System.Drawing.Size(78, 15);
            this.LblMain.TabIndex = 217;
            this.LblMain.Text = "Main Group :";
            this.LblMain.Visible = false;
            // 
            // TxtSub
            // 
            this.TxtSub.BackColor = System.Drawing.Color.White;
            this.TxtSub.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSub.Location = new System.Drawing.Point(167, 127);
            this.TxtSub.Name = "TxtSub";
            this.TxtSub.ReadOnly = true;
            this.TxtSub.Size = new System.Drawing.Size(202, 21);
            this.TxtSub.TabIndex = 219;
            this.TxtSub.Tag = "S Item Code";
            this.TxtSub.Visible = false;
            this.TxtSub.TextChanged += new System.EventHandler(this.TxtSub_TextChanged);
            this.TxtSub.DoubleClick += new System.EventHandler(this.TxtSub_DoubleClick);
            this.TxtSub.Enter += new System.EventHandler(this.TxtSub_Enter);
            this.TxtSub.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSub_KeyDown);
            this.TxtSub.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSub_KeyPress);
            this.TxtSub.Leave += new System.EventHandler(this.TxtSub_Leave);
            // 
            // LblSub
            // 
            this.LblSub.AutoSize = true;
            this.LblSub.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSub.Location = new System.Drawing.Point(90, 130);
            this.LblSub.Name = "LblSub";
            this.LblSub.Size = new System.Drawing.Size(72, 15);
            this.LblSub.TabIndex = 220;
            this.LblSub.Text = "Sub Group :";
            this.LblSub.Visible = false;
            // 
            // GridItemTransOld
            // 
            this.GridItemTransOld.AllowEditing = false;
            this.GridItemTransOld.ColumnInfo = "28,1,0,0,0,100,Columns:0{Width:48;Style:\"Font:Microsoft Sans Serif, 9pt;\";}\t";
            this.GridItemTransOld.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridItemTransOld.Location = new System.Drawing.Point(99, 152);
            this.GridItemTransOld.Name = "GridItemTransOld";
            this.GridItemTransOld.Rows.Count = 1;
            this.GridItemTransOld.Rows.DefaultSize = 20;
            this.GridItemTransOld.Size = new System.Drawing.Size(250, 90);
            this.GridItemTransOld.StyleInfo = resources.GetString("GridItemTransOld.StyleInfo");
            this.GridItemTransOld.TabIndex = 221;
            this.GridItemTransOld.Visible = false;
            this.GridItemTransOld.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.Office2007Blue;
            // 
            // LblHp3
            // 
            this.LblHp3.AutoSize = true;
            this.LblHp3.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp3.ForeColor = System.Drawing.Color.Blue;
            this.LblHp3.Location = new System.Drawing.Point(810, 153);
            this.LblHp3.Name = "LblHp3";
            this.LblHp3.Size = new System.Drawing.Size(105, 15);
            this.LblHp3.TabIndex = 199;
            this.LblHp3.Text = "Press F1 For Help";
            this.LblHp3.Visible = false;
            // 
            // Lblhp1
            // 
            this.Lblhp1.AutoSize = true;
            this.Lblhp1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.Lblhp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblhp1.ForeColor = System.Drawing.Color.Blue;
            this.Lblhp1.Location = new System.Drawing.Point(341, 57);
            this.Lblhp1.Name = "Lblhp1";
            this.Lblhp1.Size = new System.Drawing.Size(105, 15);
            this.Lblhp1.TabIndex = 197;
            this.Lblhp1.Text = "Press F1 For Help";
            this.Lblhp1.Visible = false;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.ChkCumulative);
            this.groupBox1.Controls.Add(this.ChkDatewise);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.LblTo);
            this.groupBox1.Controls.Add(this.TxtFrom);
            this.groupBox1.Controls.Add(this.LblFrom);
            this.groupBox1.Controls.Add(this.progressBar1);
            this.groupBox1.Controls.Add(this.ChkCat);
            this.groupBox1.Controls.Add(this.ChkListMainGroup);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtMain);
            this.groupBox1.Controls.Add(this.button2);
            this.groupBox1.Controls.Add(this.LblMain);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.TxtLocName);
            this.groupBox1.Controls.Add(this.TxtSub);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.LblHp4);
            this.groupBox1.Controls.Add(this.LblLocCode);
            this.groupBox1.Controls.Add(this.LblSub);
            this.groupBox1.Controls.Add(this.TxtLocCode);
            this.groupBox1.Controls.Add(this.Lblhp1);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Location = new System.Drawing.Point(14, 12);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1233, 98);
            this.groupBox1.TabIndex = 222;
            this.groupBox1.TabStop = false;
            // 
            // ChkCumulative
            // 
            this.ChkCumulative.AutoSize = true;
            this.ChkCumulative.Location = new System.Drawing.Point(451, 16);
            this.ChkCumulative.Name = "ChkCumulative";
            this.ChkCumulative.Size = new System.Drawing.Size(87, 19);
            this.ChkCumulative.TabIndex = 450;
            this.ChkCumulative.Text = "Cumulative";
            this.ChkCumulative.UseVisualStyleBackColor = true;
            // 
            // ChkDatewise
            // 
            this.ChkDatewise.AutoSize = true;
            this.ChkDatewise.Location = new System.Drawing.Point(451, 16);
            this.ChkDatewise.Name = "ChkDatewise";
            this.ChkDatewise.Size = new System.Drawing.Size(82, 19);
            this.ChkDatewise.TabIndex = 449;
            this.ChkDatewise.Text = "Date Wise";
            this.ChkDatewise.UseVisualStyleBackColor = true;
            this.ChkDatewise.Visible = false;
            this.ChkDatewise.CheckedChanged += new System.EventHandler(this.ChkDatewise_CheckedChanged);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(545, 63);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(85, 21);
            this.TxtTo.TabIndex = 448;
            this.TxtTo.Visible = false;
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(516, 65);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 447;
            this.LblTo.Text = "To :";
            this.LblTo.Visible = false;
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(545, 36);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(85, 21);
            this.TxtFrom.TabIndex = 446;
            this.TxtFrom.Visible = false;
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(499, 38);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 445;
            this.LblFrom.Text = "From :";
            this.LblFrom.Visible = false;
            // 
            // progressBar1
            // 
            this.progressBar1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(255)))), ((int)(((byte)(255)))));
            this.progressBar1.ForeColor = System.Drawing.Color.Red;
            this.progressBar1.Location = new System.Drawing.Point(964, 61);
            this.progressBar1.Name = "progressBar1";
            this.progressBar1.Size = new System.Drawing.Size(212, 23);
            this.progressBar1.TabIndex = 444;
            this.progressBar1.Visible = false;
            // 
            // ChkCat
            // 
            this.ChkCat.AutoSize = true;
            this.ChkCat.Location = new System.Drawing.Point(663, 38);
            this.ChkCat.Name = "ChkCat";
            this.ChkCat.Size = new System.Drawing.Size(39, 19);
            this.ChkCat.TabIndex = 443;
            this.ChkCat.Text = "All";
            this.ChkCat.UseVisualStyleBackColor = true;
            this.ChkCat.CheckedChanged += new System.EventHandler(this.ChkCat_CheckedChanged);
            // 
            // ChkListMainGroup
            // 
            this.ChkListMainGroup.FormattingEnabled = true;
            this.ChkListMainGroup.Location = new System.Drawing.Point(726, 11);
            this.ChkListMainGroup.Name = "ChkListMainGroup";
            this.ChkListMainGroup.Size = new System.Drawing.Size(193, 84);
            this.ChkListMainGroup.TabIndex = 442;
            this.ChkListMainGroup.SelectedIndexChanged += new System.EventHandler(this.ChkListMainGroup_SelectedIndexChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(38, 133);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(78, 15);
            this.label1.TabIndex = 221;
            this.label1.Text = "Main Group :";
            this.label1.Visible = false;
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.White;
            this.button2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button2.BackgroundImage")));
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.White;
            this.button2.Location = new System.Drawing.Point(1125, 24);
            this.button2.Margin = new System.Windows.Forms.Padding(4);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(100, 32);
            this.button2.TabIndex = 213;
            this.button2.Text = "&Export";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.White;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(1026, 24);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(4);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(100, 32);
            this.BtnRefresh.TabIndex = 200;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(927, 24);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 32);
            this.BtnProcess.TabIndex = 13;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdSummary);
            this.groupBox2.Controls.Add(this.GridOverallTransactionItemwiseTracking);
            this.groupBox2.Location = new System.Drawing.Point(11, 112);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1233, 435);
            this.groupBox2.TabIndex = 223;
            this.groupBox2.TabStop = false;
            // 
            // GrdSummary
            // 
            this.GrdSummary.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdSummary.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdSummary.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.GrdSummary.ColumnInfo = "0,0,0,0,0,100,Columns:";
            this.GrdSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdSummary.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdSummary.Location = new System.Drawing.Point(12, 20);
            this.GrdSummary.Name = "GrdSummary";
            this.GrdSummary.NewRowWatermark = "Click to add new row";
            this.GrdSummary.Rows.Count = 1;
            this.GrdSummary.Rows.DefaultSize = 20;
            this.GrdSummary.ScrollOptions = ((C1.Win.C1FlexGrid.ScrollFlags)((C1.Win.C1FlexGrid.ScrollFlags.DelayedScroll | C1.Win.C1FlexGrid.ScrollFlags.ShowScrollTips)));
            this.GrdSummary.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.GrdSummary.ShowCellLabels = true;
            this.GrdSummary.ShowCursor = true;
            this.GrdSummary.Size = new System.Drawing.Size(1216, 399);
            this.GrdSummary.StyleInfo = resources.GetString("GrdSummary.StyleInfo");
            this.GrdSummary.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdSummary.TabIndex = 465;
            this.GrdSummary.TabStop = false;
            this.GrdSummary.Tree.LineColor = System.Drawing.Color.Black;
            this.GrdSummary.LeaveCell += new System.EventHandler(this.GrdSummary_LeaveCell);
            this.GrdSummary.EnterCell += new System.EventHandler(this.GrdSummary_EnterCell);
            this.GrdSummary.Click += new System.EventHandler(this.GrdSummary_Click);
            this.GrdSummary.Validated += new System.EventHandler(this.GrdSummary_Validated);
            // 
            // GridOverallTransactionItemwiseTracking
            // 
            this.GridOverallTransactionItemwiseTracking.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Columns;
            this.GridOverallTransactionItemwiseTracking.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.GridOverallTransactionItemwiseTracking.BackColorAlternate = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.GridOverallTransactionItemwiseTracking.BackColorFixed = System.Drawing.Color.Thistle;
            this.GridOverallTransactionItemwiseTracking.BackColorSel = System.Drawing.SystemColors.InactiveCaption;
            this.GridOverallTransactionItemwiseTracking.Cols = 1;
            this.GridOverallTransactionItemwiseTracking.ColumnInfo = "1,1,0,0,0,100,Columns:0{AllowMerging:True;}\t";
            this.GridOverallTransactionItemwiseTracking.ExtendLastCol = true;
            this.GridOverallTransactionItemwiseTracking.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GridOverallTransactionItemwiseTracking.ForeColorFixed = System.Drawing.Color.White;
            this.GridOverallTransactionItemwiseTracking.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GridOverallTransactionItemwiseTracking.Location = new System.Drawing.Point(12, 20);
            this.GridOverallTransactionItemwiseTracking.Name = "GridOverallTransactionItemwiseTracking";
            this.GridOverallTransactionItemwiseTracking.NodeClosedPicture = null;
            this.GridOverallTransactionItemwiseTracking.NodeOpenPicture = null;
            this.GridOverallTransactionItemwiseTracking.OutlineCol = -1;
            this.GridOverallTransactionItemwiseTracking.RowHeightMin = 22;
            this.GridOverallTransactionItemwiseTracking.Rows = 1;
            this.GridOverallTransactionItemwiseTracking.Size = new System.Drawing.Size(1215, 399);
            this.GridOverallTransactionItemwiseTracking.StyleInfo = resources.GetString("GridOverallTransactionItemwiseTracking.StyleInfo");
            this.GridOverallTransactionItemwiseTracking.TabIndex = 0;
            this.GridOverallTransactionItemwiseTracking.TreeColor = System.Drawing.Color.DarkGray;
            this.GridOverallTransactionItemwiseTracking.Visible = false;
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "JobCard No";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 130;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "JobCard Date";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 270;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "GRN No";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            this.dataGridViewTextBoxColumn3.Width = 200;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Supplier Code";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            this.dataGridViewTextBoxColumn4.Width = 150;
            // 
            // dataGridViewTextBoxColumn5
            // 
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            this.dataGridViewTextBoxColumn5.DefaultCellStyle = dataGridViewCellStyle1;
            this.dataGridViewTextBoxColumn5.HeaderText = "Supplier Name";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.ReadOnly = true;
            this.dataGridViewTextBoxColumn5.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn5.Width = 200;
            // 
            // dataGridViewTextBoxColumn6
            // 
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F0";
            this.dataGridViewTextBoxColumn6.DefaultCellStyle = dataGridViewCellStyle2;
            this.dataGridViewTextBoxColumn6.HeaderText = "Item Code";
            this.dataGridViewTextBoxColumn6.Name = "dataGridViewTextBoxColumn6";
            this.dataGridViewTextBoxColumn6.ReadOnly = true;
            this.dataGridViewTextBoxColumn6.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn6.Width = 150;
            // 
            // dataGridViewTextBoxColumn7
            // 
            this.dataGridViewTextBoxColumn7.HeaderText = "Item Name";
            this.dataGridViewTextBoxColumn7.Name = "dataGridViewTextBoxColumn7";
            this.dataGridViewTextBoxColumn7.ReadOnly = true;
            this.dataGridViewTextBoxColumn7.Width = 200;
            // 
            // dataGridViewTextBoxColumn8
            // 
            this.dataGridViewTextBoxColumn8.HeaderText = "Reson";
            this.dataGridViewTextBoxColumn8.Name = "dataGridViewTextBoxColumn8";
            this.dataGridViewTextBoxColumn8.Width = 200;
            // 
            // OverallTransactionItemwiseTracking
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.ClientSize = new System.Drawing.Size(1257, 559);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.LblHp3);
            this.Controls.Add(this.GridItemTransOld);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.Black;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "OverallTransactionItemwiseTracking";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Overall Transaction Item Wise Tracking";
            this.Activated += new System.EventHandler(this.FrmJobInitiationNote_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmJobInitiationNote_FormClosing);
            this.Load += new System.EventHandler(this.FrmJobInitiationNote_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GridItemTransOld)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GridOverallTransactionItemwiseTracking)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn7;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn8;
        private System.Windows.Forms.TextBox TxtItemCode;
        public System.Windows.Forms.Label LblLocCode;
        public System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Label LblHp4;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.TextBox TxtMain;
        private System.Windows.Forms.Label LblMain;
        private System.Windows.Forms.TextBox TxtSub;
        private System.Windows.Forms.Label LblSub;
        private C1.Win.C1FlexGrid.C1FlexGrid GridItemTransOld;
        private System.Windows.Forms.Label LblHp3;
        private System.Windows.Forms.Label Lblhp1;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.CheckBox ChkCat;
        private System.Windows.Forms.CheckedListBox ChkListMainGroup;
        private System.Windows.Forms.ProgressBar progressBar1;
        private System.Windows.Forms.CheckBox ChkDatewise;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblFrom;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GridOverallTransactionItemwiseTracking;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSummary;
        private System.Windows.Forms.CheckBox ChkCumulative;
    }
}