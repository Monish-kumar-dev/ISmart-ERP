namespace SWOT_MFG
{
    partial class FrmItemVsStageWiseReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmItemVsStageWiseReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtWono = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.LblWono = new System.Windows.Forms.Label();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.LblCustomer = new System.Windows.Forms.Label();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.ChkallSubGroup = new System.Windows.Forms.CheckBox();
            this.label7 = new System.Windows.Forms.Label();
            this.ChklistSubgroup = new System.Windows.Forms.CheckedListBox();
            this.ChkMainGroupAll = new System.Windows.Forms.CheckBox();
            this.LblEntryNo = new System.Windows.Forms.Label();
            this.ChkListMainGroup = new System.Windows.Forms.CheckedListBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GRDITEM = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GRDITEM)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TxtWono);
            this.groupBox1.Controls.Add(this.label8);
            this.groupBox1.Controls.Add(this.LblWono);
            this.groupBox1.Controls.Add(this.TxtCustName);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.LblCustomer);
            this.groupBox1.Controls.Add(this.TxtCustCode);
            this.groupBox1.Controls.Add(this.ChkallSubGroup);
            this.groupBox1.Controls.Add(this.label7);
            this.groupBox1.Controls.Add(this.ChklistSubgroup);
            this.groupBox1.Controls.Add(this.ChkMainGroupAll);
            this.groupBox1.Controls.Add(this.LblEntryNo);
            this.groupBox1.Controls.Add(this.ChkListMainGroup);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1115, 110);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // TxtWono
            // 
            this.TxtWono.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtWono.Location = new System.Drawing.Point(451, 81);
            this.TxtWono.Name = "TxtWono";
            this.TxtWono.Size = new System.Drawing.Size(218, 20);
            this.TxtWono.TabIndex = 6827;
            this.TxtWono.Visible = false;
            this.TxtWono.DoubleClick += new System.EventHandler(this.TxtWono_DoubleClick);
            this.TxtWono.Enter += new System.EventHandler(this.TxtWono_Enter);
            this.TxtWono.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtWono_KeyDown);
            this.TxtWono.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtWono_KeyPress);
            this.TxtWono.Leave += new System.EventHandler(this.TxtWono_Leave);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(673, 85);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(48, 13);
            this.label8.TabIndex = 6826;
            this.label8.Text = "Press F1";
            this.label8.Visible = false;
            // 
            // LblWono
            // 
            this.LblWono.AutoSize = true;
            this.LblWono.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblWono.Location = new System.Drawing.Point(397, 81);
            this.LblWono.Name = "LblWono";
            this.LblWono.Size = new System.Drawing.Size(47, 15);
            this.LblWono.TabIndex = 6825;
            this.LblWono.Text = "WoNo :";
            this.LblWono.Visible = false;
            // 
            // TxtCustName
            // 
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Enabled = false;
            this.TxtCustName.Location = new System.Drawing.Point(81, 72);
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.Size = new System.Drawing.Size(218, 20);
            this.TxtCustName.TabIndex = 6824;
            this.TxtCustName.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(306, 76);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(48, 13);
            this.label5.TabIndex = 6823;
            this.label5.Text = "Press F1";
            this.label5.Visible = false;
            // 
            // LblCustomer
            // 
            this.LblCustomer.AutoSize = true;
            this.LblCustomer.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustomer.Location = new System.Drawing.Point(13, 74);
            this.LblCustomer.Name = "LblCustomer";
            this.LblCustomer.Size = new System.Drawing.Size(66, 15);
            this.LblCustomer.TabIndex = 6821;
            this.LblCustomer.Text = "Customer :";
            this.LblCustomer.Visible = false;
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Location = new System.Drawing.Point(81, 72);
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.Size = new System.Drawing.Size(218, 20);
            this.TxtCustCode.TabIndex = 6822;
            this.TxtCustCode.Visible = false;
            // 
            // ChkallSubGroup
            // 
            this.ChkallSubGroup.AutoSize = true;
            this.ChkallSubGroup.Location = new System.Drawing.Point(664, 42);
            this.ChkallSubGroup.Name = "ChkallSubGroup";
            this.ChkallSubGroup.Size = new System.Drawing.Size(37, 17);
            this.ChkallSubGroup.TabIndex = 6820;
            this.ChkallSubGroup.Text = "All";
            this.ChkallSubGroup.UseVisualStyleBackColor = true;
            this.ChkallSubGroup.Visible = false;
            this.ChkallSubGroup.CheckedChanged += new System.EventHandler(this.ChkallSubGroup_CheckedChanged);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(635, 14);
            this.label7.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(69, 14);
            this.label7.TabIndex = 6818;
            this.label7.Text = "Sub Group :";
            this.label7.Visible = false;
            // 
            // ChklistSubgroup
            // 
            this.ChklistSubgroup.FormattingEnabled = true;
            this.ChklistSubgroup.Location = new System.Drawing.Point(711, 13);
            this.ChklistSubgroup.Name = "ChklistSubgroup";
            this.ChklistSubgroup.ScrollAlwaysVisible = true;
            this.ChklistSubgroup.Size = new System.Drawing.Size(172, 64);
            this.ChklistSubgroup.TabIndex = 6819;
            this.ChklistSubgroup.Visible = false;
            // 
            // ChkMainGroupAll
            // 
            this.ChkMainGroupAll.AutoSize = true;
            this.ChkMainGroupAll.Location = new System.Drawing.Point(407, 40);
            this.ChkMainGroupAll.Name = "ChkMainGroupAll";
            this.ChkMainGroupAll.Size = new System.Drawing.Size(37, 17);
            this.ChkMainGroupAll.TabIndex = 6817;
            this.ChkMainGroupAll.Text = "All";
            this.ChkMainGroupAll.UseVisualStyleBackColor = true;
            this.ChkMainGroupAll.Visible = false;
            this.ChkMainGroupAll.CheckedChanged += new System.EventHandler(this.ChkMainGroupAll_CheckedChanged);
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.Location = new System.Drawing.Point(367, 14);
            this.LblEntryNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(77, 14);
            this.LblEntryNo.TabIndex = 6815;
            this.LblEntryNo.Text = "Main Group :";
            this.LblEntryNo.Visible = false;
            // 
            // ChkListMainGroup
            // 
            this.ChkListMainGroup.FormattingEnabled = true;
            this.ChkListMainGroup.Location = new System.Drawing.Point(451, 12);
            this.ChkListMainGroup.Name = "ChkListMainGroup";
            this.ChkListMainGroup.ScrollAlwaysVisible = true;
            this.ChkListMainGroup.Size = new System.Drawing.Size(172, 64);
            this.ChkListMainGroup.TabIndex = 6816;
            this.ChkListMainGroup.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(306, 19);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(48, 13);
            this.label4.TabIndex = 472;
            this.label4.Text = "Press F1";
            this.label4.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(10, 16);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(69, 15);
            this.label3.TabIndex = 469;
            this.label3.Text = "Item Code :";
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(1038, 33);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 468;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Image = ((System.Drawing.Image)(resources.GetObject("BtnPrint.Image")));
            this.BtnPrint.Location = new System.Drawing.Point(1076, 33);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(33, 28);
            this.BtnPrint.TabIndex = 467;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(995, 33);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(38, 28);
            this.BtnRefresh.TabIndex = 466;
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(891, 33);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(98, 27);
            this.BtnProcess.TabIndex = 465;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // DTP2
            // 
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP2.Location = new System.Drawing.Point(270, 45);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(108, 20);
            this.DTP2.TabIndex = 464;
            // 
            // DTP1
            // 
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP1.Location = new System.Drawing.Point(82, 45);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(108, 20);
            this.DTP1.TabIndex = 463;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(211, 46);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 462;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(8, 46);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 461;
            this.label1.Text = "From Date :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Location = new System.Drawing.Point(81, 15);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.Size = new System.Drawing.Size(218, 20);
            this.TxtItemName.TabIndex = 471;
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Location = new System.Drawing.Point(81, 15);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.Size = new System.Drawing.Size(218, 20);
            this.TxtItemCode.TabIndex = 470;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GRDITEM);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 110);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1115, 471);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GRDITEM
            // 
            this.GRDITEM.AllowAddNew = true;
            this.GRDITEM.AllowFiltering = true;
            this.GRDITEM.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.GRDITEM.BackColorBkg = System.Drawing.SystemColors.Window;
            this.GRDITEM.BackColorFixed = System.Drawing.Color.LightSteelBlue;
            this.GRDITEM.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GRDITEM.Cols = 1;
            this.GRDITEM.ColumnInfo = "1,0,0,0,0,95,Columns:0{AllowSorting:False;}\t";
            this.GRDITEM.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GRDITEM.ExtendLastCol = true;
            this.GRDITEM.FixedCols = 0;
            this.GRDITEM.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GRDITEM.GridColor = System.Drawing.Color.Silver;
            this.GRDITEM.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GRDITEM.Location = new System.Drawing.Point(3, 16);
            this.GRDITEM.Name = "GRDITEM";
            this.GRDITEM.NodeClosedPicture = null;
            this.GRDITEM.NodeOpenPicture = null;
            this.GRDITEM.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GRDITEM.OutlineCol = -1;
            this.GRDITEM.RowHeightMin = 23;
            this.GRDITEM.Rows = 1;
            this.GRDITEM.SelectionMode = C1.Win.C1FlexGrid.Classic.SelModeSettings.flexSelectionByRow;
            this.GRDITEM.ShowCellLabels = true;
            this.GRDITEM.Size = new System.Drawing.Size(1109, 452);
            this.GRDITEM.StyleInfo = resources.GetString("GRDITEM.StyleInfo");
            this.GRDITEM.TabIndex = 431;
            this.GRDITEM.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GRDITEM.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmItemVsStageWiseReport
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1115, 581);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmItemVsStageWiseReport";
            this.Text = "Item Vs Stage Wise ";
            this.Load += new System.EventHandler(this.FrmItemVsStageWiseReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GRDITEM)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GRDITEM;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.CheckBox ChkallSubGroup;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.CheckedListBox ChklistSubgroup;
        private System.Windows.Forms.CheckBox ChkMainGroupAll;
        private System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.CheckedListBox ChkListMainGroup;
        private System.Windows.Forms.TextBox TxtWono;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label LblWono;
        private System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label LblCustomer;
        private System.Windows.Forms.TextBox TxtCustCode;
    }
}