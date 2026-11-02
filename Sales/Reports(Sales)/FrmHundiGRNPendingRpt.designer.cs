namespace SWOT_MFG
{
    partial class FrmHundiGRNPendingReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmHundiGRNPendingReport));
            this.Btnrefresh = new System.Windows.Forms.Button();
            this.btnHome = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.TxtlocationName = new System.Windows.Forms.TextBox();
            this.LblSupCode = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.LblHelpSpec = new System.Windows.Forms.Label();
            this.lblPo = new System.Windows.Forms.Label();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtPartName = new System.Windows.Forms.TextBox();
            this.TxtPartCode = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.GrdPOFlx = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.TxtGRNDate = new System.Windows.Forms.TextBox();
            this.TxtGRNNo = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPOFlx)).BeginInit();
            this.SuspendLayout();
            // 
            // Btnrefresh
            // 
            this.Btnrefresh.BackColor = System.Drawing.SystemColors.Control;
            this.Btnrefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.Btnrefresh.ForeColor = System.Drawing.Color.Black;
            this.Btnrefresh.Location = new System.Drawing.Point(1086, 10);
            this.Btnrefresh.Name = "Btnrefresh";
            this.Btnrefresh.Size = new System.Drawing.Size(68, 25);
            this.Btnrefresh.TabIndex = 466;
            this.Btnrefresh.Text = "&Refresh";
            this.Btnrefresh.UseVisualStyleBackColor = false;
            this.Btnrefresh.Click += new System.EventHandler(this.Btnrefresh_Click);
            // 
            // btnHome
            // 
            this.btnHome.BackColor = System.Drawing.SystemColors.Control;
            this.btnHome.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnHome.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnHome.ForeColor = System.Drawing.Color.Black;
            this.btnHome.Location = new System.Drawing.Point(999, 10);
            this.btnHome.Name = "btnHome";
            this.btnHome.Size = new System.Drawing.Size(82, 25);
            this.btnHome.TabIndex = 464;
            this.btnHome.Text = "&Process";
            this.btnHome.UseVisualStyleBackColor = false;
            this.btnHome.Click += new System.EventHandler(this.btnHome_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1158, 10);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(68, 25);
            this.BtnExport.TabIndex = 465;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // TxtlocationName
            // 
            this.TxtlocationName.AcceptsReturn = true;
            this.TxtlocationName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtlocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtlocationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtlocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtlocationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtlocationName.Location = new System.Drawing.Point(33, 15);
            this.TxtlocationName.MaxLength = 25;
            this.TxtlocationName.Name = "TxtlocationName";
            this.TxtlocationName.ReadOnly = true;
            this.TxtlocationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtlocationName.Size = new System.Drawing.Size(10, 21);
            this.TxtlocationName.TabIndex = 460;
            this.TxtlocationName.Tag = "";
            this.TxtlocationName.Visible = false;
            // 
            // LblSupCode
            // 
            this.LblSupCode.AutoSize = true;
            this.LblSupCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblSupCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblSupCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblSupCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSupCode.Location = new System.Drawing.Point(4, 7);
            this.LblSupCode.Name = "LblSupCode";
            this.LblSupCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblSupCode.Size = new System.Drawing.Size(70, 15);
            this.LblSupCode.TabIndex = 459;
            this.LblSupCode.Text = "Invoice No :";
            this.LblSupCode.Visible = false;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.AcceptsReturn = true;
            this.TxtLocationCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationCode.Location = new System.Drawing.Point(33, 9);
            this.TxtLocationCode.MaxLength = 25;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationCode.Size = new System.Drawing.Size(10, 21);
            this.TxtLocationCode.TabIndex = 458;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.Visible = false;
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(54, 21);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(66, 15);
            this.label2.TabIndex = 469;
            this.label2.Text = "Customer :";
            // 
            // LblHelpSpec
            // 
            this.LblHelpSpec.AutoSize = true;
            this.LblHelpSpec.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelpSpec.ForeColor = System.Drawing.Color.Blue;
            this.LblHelpSpec.Location = new System.Drawing.Point(9, 9);
            this.LblHelpSpec.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblHelpSpec.Name = "LblHelpSpec";
            this.LblHelpSpec.Size = new System.Drawing.Size(63, 15);
            this.LblHelpSpec.TabIndex = 470;
            this.LblHelpSpec.Text = "Press F1 *";
            this.LblHelpSpec.Visible = false;
            // 
            // lblPo
            // 
            this.lblPo.AutoSize = true;
            this.lblPo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lblPo.Cursor = System.Windows.Forms.Cursors.Default;
            this.lblPo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblPo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.lblPo.Location = new System.Drawing.Point(43, 79);
            this.lblPo.Name = "lblPo";
            this.lblPo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.lblPo.Size = new System.Drawing.Size(67, 15);
            this.lblPo.TabIndex = 471;
            this.lblPo.Text = "Part Code :";
            this.lblPo.Visible = false;
            // 
            // TxtCustName
            // 
            this.TxtCustName.AcceptsReturn = true;
            this.TxtCustName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCustName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtCustName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustName.Location = new System.Drawing.Point(215, 18);
            this.TxtCustName.MaxLength = 25;
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.ReadOnly = true;
            this.TxtCustName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustName.Size = new System.Drawing.Size(309, 21);
            this.TxtCustName.TabIndex = 473;
            this.TxtCustName.Tag = "";
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.AcceptsReturn = true;
            this.TxtCustCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtCustCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustCode.Location = new System.Drawing.Point(121, 18);
            this.TxtCustCode.MaxLength = 25;
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.ReadOnly = true;
            this.TxtCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustCode.Size = new System.Drawing.Size(203, 21);
            this.TxtCustCode.TabIndex = 472;
            this.TxtCustCode.Tag = "";
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.TxtCustCode_DoubleClick);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustCode_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(525, 21);
            this.label1.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(63, 15);
            this.label1.TabIndex = 474;
            this.label1.Text = "Press F1 *";
            this.label1.Visible = false;
            // 
            // TxtPartName
            // 
            this.TxtPartName.AcceptsReturn = true;
            this.TxtPartName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPartName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtPartName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPartName.Location = new System.Drawing.Point(251, 76);
            this.TxtPartName.MaxLength = 25;
            this.TxtPartName.Name = "TxtPartName";
            this.TxtPartName.ReadOnly = true;
            this.TxtPartName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPartName.Size = new System.Drawing.Size(396, 21);
            this.TxtPartName.TabIndex = 476;
            this.TxtPartName.Tag = "";
            this.TxtPartName.Visible = false;
            // 
            // TxtPartCode
            // 
            this.TxtPartCode.AcceptsReturn = true;
            this.TxtPartCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPartCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPartCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtPartCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPartCode.Location = new System.Drawing.Point(114, 76);
            this.TxtPartCode.MaxLength = 25;
            this.TxtPartCode.Name = "TxtPartCode";
            this.TxtPartCode.ReadOnly = true;
            this.TxtPartCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPartCode.Size = new System.Drawing.Size(326, 21);
            this.TxtPartCode.TabIndex = 475;
            this.TxtPartCode.Tag = "";
            this.TxtPartCode.Visible = false;
            this.TxtPartCode.DoubleClick += new System.EventHandler(this.TxtPartCode_DoubleClick);
            this.TxtPartCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartCode_KeyDown);
            this.TxtPartCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartCode_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(625, 15);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(71, 15);
            this.label3.TabIndex = 477;
            this.label3.Text = "From Date :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(798, 16);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(56, 15);
            this.label4.TabIndex = 478;
            this.label4.Text = "To Date :";
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(772, 13);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(21, 21);
            this.DTP1.TabIndex = 479;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtFrom
            // 
            this.TxtFrom.AcceptsReturn = true;
            this.TxtFrom.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtFrom.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtFrom.Location = new System.Drawing.Point(697, 13);
            this.TxtFrom.MaxLength = 25;
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtFrom.Size = new System.Drawing.Size(96, 21);
            this.TxtFrom.TabIndex = 480;
            this.TxtFrom.Tag = "";
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            this.TxtFrom.Validated += new System.EventHandler(this.TxtFrom_Validated);
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(931, 15);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(21, 21);
            this.DTP2.TabIndex = 481;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.AcceptsReturn = true;
            this.TxtTo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtTo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtTo.Location = new System.Drawing.Point(855, 15);
            this.TxtTo.MaxLength = 25;
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtTo.Size = new System.Drawing.Size(96, 21);
            this.TxtTo.TabIndex = 482;
            this.TxtTo.Tag = "";
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // GrdPOFlx
            // 
            this.GrdPOFlx.BackColor = System.Drawing.Color.White;
            this.GrdPOFlx.BackColorAlternate = System.Drawing.Color.White;
            this.GrdPOFlx.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdPOFlx.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdPOFlx.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdPOFlx.Cols = 26;
            this.GrdPOFlx.ColumnInfo = "26,1,0,0,0,100,Columns:";
            this.GrdPOFlx.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdPOFlx.ForeColor = System.Drawing.Color.Black;
            this.GrdPOFlx.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdPOFlx.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdPOFlx.GridColor = System.Drawing.Color.Wheat;
            this.GrdPOFlx.GridColorFixed = System.Drawing.Color.Black;
            this.GrdPOFlx.Location = new System.Drawing.Point(12, 80);
            this.GrdPOFlx.Name = "GrdPOFlx";
            this.GrdPOFlx.NodeClosedPicture = null;
            this.GrdPOFlx.NodeOpenPicture = null;
            this.GrdPOFlx.OutlineCol = -1;
            this.GrdPOFlx.Rows = 2;
            this.GrdPOFlx.Size = new System.Drawing.Size(1234, 444);
            this.GrdPOFlx.StyleInfo = resources.GetString("GrdPOFlx.StyleInfo");
            this.GrdPOFlx.TabIndex = 483;
            this.GrdPOFlx.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // TxtGRNDate
            // 
            this.TxtGRNDate.AcceptsReturn = true;
            this.TxtGRNDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtGRNDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGRNDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtGRNDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtGRNDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtGRNDate.Location = new System.Drawing.Point(829, 49);
            this.TxtGRNDate.MaxLength = 25;
            this.TxtGRNDate.Name = "TxtGRNDate";
            this.TxtGRNDate.ReadOnly = true;
            this.TxtGRNDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtGRNDate.Size = new System.Drawing.Size(396, 21);
            this.TxtGRNDate.TabIndex = 486;
            this.TxtGRNDate.Tag = "";
            this.TxtGRNDate.Visible = false;
            // 
            // TxtGRNNo
            // 
            this.TxtGRNNo.AcceptsReturn = true;
            this.TxtGRNNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtGRNNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGRNNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtGRNNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtGRNNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtGRNNo.Location = new System.Drawing.Point(692, 49);
            this.TxtGRNNo.MaxLength = 25;
            this.TxtGRNNo.Name = "TxtGRNNo";
            this.TxtGRNNo.ReadOnly = true;
            this.TxtGRNNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtGRNNo.Size = new System.Drawing.Size(326, 21);
            this.TxtGRNNo.TabIndex = 485;
            this.TxtGRNNo.Tag = "";
            this.TxtGRNNo.Visible = false;
            this.TxtGRNNo.DoubleClick += new System.EventHandler(this.TxtGRNNo_DoubleClick);
            this.TxtGRNNo.Enter += new System.EventHandler(this.TxtGRNNo_Enter);
            this.TxtGRNNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtGRNNo_KeyDown);
            this.TxtGRNNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGRNNo_KeyPress);
            this.TxtGRNNo.Leave += new System.EventHandler(this.TxtGRNNo_Leave);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label5.Cursor = System.Windows.Forms.Cursors.Default;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label5.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label5.Location = new System.Drawing.Point(626, 51);
            this.label5.Name = "label5";
            this.label5.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label5.Size = new System.Drawing.Size(59, 15);
            this.label5.TabIndex = 484;
            this.label5.Text = "GRN No :";
            this.label5.Visible = false;
            // 
            // FrmHundiGRNPendingReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1258, 565);
            this.Controls.Add(this.TxtGRNDate);
            this.Controls.Add(this.TxtGRNNo);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.GrdPOFlx);
            this.Controls.Add(this.DTP2);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.DTP1);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.TxtPartName);
            this.Controls.Add(this.TxtPartCode);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtCustName);
            this.Controls.Add(this.TxtCustCode);
            this.Controls.Add(this.lblPo);
            this.Controls.Add(this.LblHelpSpec);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.Btnrefresh);
            this.Controls.Add(this.btnHome);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.TxtlocationName);
            this.Controls.Add(this.LblSupCode);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.TxtFrom);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Name = "FrmHundiGRNPendingReport";
            this.Text = "Hundi Grn Pending";
            this.Load += new System.EventHandler(this.FrmPartSalesRpt_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdPOFlx)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button Btnrefresh;
        private System.Windows.Forms.Button btnHome;
        private System.Windows.Forms.Button BtnExport;
        public System.Windows.Forms.TextBox TxtlocationName;
        public System.Windows.Forms.Label LblSupCode;
        public System.Windows.Forms.TextBox TxtLocationCode;
        public System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label LblHelpSpec;
        public System.Windows.Forms.Label lblPo;
        public System.Windows.Forms.TextBox TxtCustName;
        public System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.Label label1;
        public System.Windows.Forms.TextBox TxtPartName;
        public System.Windows.Forms.TextBox TxtPartCode;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.DateTimePicker DTP1;
        public System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.DateTimePicker DTP2;
        public System.Windows.Forms.TextBox TxtTo;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdPOFlx;
        public System.Windows.Forms.TextBox TxtGRNDate;
        public System.Windows.Forms.TextBox TxtGRNNo;
        public System.Windows.Forms.Label label5;
    }
}