namespace SWOT_MFG
{
    partial class FrmProductionEntryReports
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProductionEntryReports));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label6 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.Lblhp1 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtRetName = new System.Windows.Forms.TextBox();
            this.TxtRetCode = new System.Windows.Forms.TextBox();
            this.LblRetItemCode = new System.Windows.Forms.Label();
            this.TxtOpName = new System.Windows.Forms.TextBox();
            this.TxtOpCode = new System.Windows.Forms.TextBox();
            this.LblOperator = new System.Windows.Forms.Label();
            this.TxtMacName = new System.Windows.Forms.TextBox();
            this.TxtMacCode = new System.Windows.Forms.TextBox();
            this.LblMac = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.LblFG = new System.Windows.Forms.Label();
            this.FlxProEntryReport = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxProEntryReport)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.Lblhp1);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtRetName);
            this.groupBox1.Controls.Add(this.TxtRetCode);
            this.groupBox1.Controls.Add(this.LblRetItemCode);
            this.groupBox1.Controls.Add(this.TxtOpName);
            this.groupBox1.Controls.Add(this.TxtOpCode);
            this.groupBox1.Controls.Add(this.LblOperator);
            this.groupBox1.Controls.Add(this.TxtMacName);
            this.groupBox1.Controls.Add(this.TxtMacCode);
            this.groupBox1.Controls.Add(this.LblMac);
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Controls.Add(this.LblFG);
            this.groupBox1.Location = new System.Drawing.Point(3, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1228, 101);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrint.BackgroundImage")));
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.White;
            this.BtnPrint.Location = new System.Drawing.Point(1141, 45);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(75, 30);
            this.BtnPrint.TabIndex = 446;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = true;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(1141, 13);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 30);
            this.BtnExport.TabIndex = 445;
            this.BtnExport.Text = "&Export To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(1060, 45);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 444;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(1060, 13);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 443;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(430, 74);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(105, 15);
            this.label6.TabIndex = 442;
            this.label6.Text = "Press F1 For Help";
            this.label6.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(430, 46);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(105, 15);
            this.label4.TabIndex = 440;
            this.label4.Text = "Press F1 For Help";
            this.label4.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(939, 46);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(105, 15);
            this.label3.TabIndex = 439;
            this.label3.Text = "Press F1 For Help";
            this.label3.Visible = false;
            // 
            // Lblhp1
            // 
            this.Lblhp1.AutoSize = true;
            this.Lblhp1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.Lblhp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblhp1.ForeColor = System.Drawing.Color.Blue;
            this.Lblhp1.Location = new System.Drawing.Point(430, 20);
            this.Lblhp1.Name = "Lblhp1";
            this.Lblhp1.Size = new System.Drawing.Size(105, 15);
            this.Lblhp1.TabIndex = 438;
            this.Lblhp1.Text = "Press F1 For Help";
            this.Lblhp1.Visible = false;
            // 
            // DTP2
            // 
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP2.Location = new System.Drawing.Point(821, 16);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(99, 20);
            this.DTP2.TabIndex = 437;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP1.Location = new System.Drawing.Point(641, 16);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(99, 20);
            this.DTP1.TabIndex = 434;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(759, 20);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 436;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(568, 20);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 433;
            this.label1.Text = "From Date :";
            // 
            // TxtRetName
            // 
            this.TxtRetName.Location = new System.Drawing.Point(229, 73);
            this.TxtRetName.Name = "TxtRetName";
            this.TxtRetName.Size = new System.Drawing.Size(195, 20);
            this.TxtRetName.TabIndex = 232;
            // 
            // TxtRetCode
            // 
            this.TxtRetCode.Location = new System.Drawing.Point(132, 73);
            this.TxtRetCode.Name = "TxtRetCode";
            this.TxtRetCode.Size = new System.Drawing.Size(100, 20);
            this.TxtRetCode.TabIndex = 230;
            this.TxtRetCode.DoubleClick += new System.EventHandler(this.TxtRetCode_DoubleClick);
            this.TxtRetCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtRetCode_KeyDown);
            this.TxtRetCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtRetCode_KeyPress);
            // 
            // LblRetItemCode
            // 
            this.LblRetItemCode.AutoSize = true;
            this.LblRetItemCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblRetItemCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblRetItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRetItemCode.ForeColor = System.Drawing.Color.Black;
            this.LblRetItemCode.Location = new System.Drawing.Point(19, 74);
            this.LblRetItemCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblRetItemCode.Name = "LblRetItemCode";
            this.LblRetItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblRetItemCode.Size = new System.Drawing.Size(106, 15);
            this.LblRetItemCode.TabIndex = 229;
            this.LblRetItemCode.Text = "Return ItemCode :";
            // 
            // TxtOpName
            // 
            this.TxtOpName.Location = new System.Drawing.Point(738, 45);
            this.TxtOpName.Name = "TxtOpName";
            this.TxtOpName.Size = new System.Drawing.Size(195, 20);
            this.TxtOpName.TabIndex = 222;
            // 
            // TxtOpCode
            // 
            this.TxtOpCode.Location = new System.Drawing.Point(641, 45);
            this.TxtOpCode.Name = "TxtOpCode";
            this.TxtOpCode.Size = new System.Drawing.Size(99, 20);
            this.TxtOpCode.TabIndex = 221;
            this.TxtOpCode.DoubleClick += new System.EventHandler(this.TxtOpCode_DoubleClick);
            this.TxtOpCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtOpCode_KeyDown);
            this.TxtOpCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtOpCode_KeyPress);
            // 
            // LblOperator
            // 
            this.LblOperator.AutoSize = true;
            this.LblOperator.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblOperator.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblOperator.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblOperator.ForeColor = System.Drawing.Color.Black;
            this.LblOperator.Location = new System.Drawing.Point(578, 46);
            this.LblOperator.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblOperator.Name = "LblOperator";
            this.LblOperator.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblOperator.Size = new System.Drawing.Size(61, 15);
            this.LblOperator.TabIndex = 220;
            this.LblOperator.Text = "Operator :";
            // 
            // TxtMacName
            // 
            this.TxtMacName.Location = new System.Drawing.Point(229, 45);
            this.TxtMacName.Name = "TxtMacName";
            this.TxtMacName.Size = new System.Drawing.Size(195, 20);
            this.TxtMacName.TabIndex = 219;
            // 
            // TxtMacCode
            // 
            this.TxtMacCode.Location = new System.Drawing.Point(132, 45);
            this.TxtMacCode.Name = "TxtMacCode";
            this.TxtMacCode.Size = new System.Drawing.Size(99, 20);
            this.TxtMacCode.TabIndex = 218;
            this.TxtMacCode.DoubleClick += new System.EventHandler(this.TxtMacCode_DoubleClick);
            this.TxtMacCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMacCode_KeyDown);
            this.TxtMacCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMacCode_KeyPress);
            // 
            // LblMac
            // 
            this.LblMac.AutoSize = true;
            this.LblMac.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblMac.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblMac.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMac.ForeColor = System.Drawing.Color.Black;
            this.LblMac.Location = new System.Drawing.Point(64, 46);
            this.LblMac.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMac.Name = "LblMac";
            this.LblMac.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblMac.Size = new System.Drawing.Size(61, 15);
            this.LblMac.TabIndex = 217;
            this.LblMac.Text = "Machine :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.Location = new System.Drawing.Point(229, 19);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.Size = new System.Drawing.Size(195, 20);
            this.TxtItemName.TabIndex = 216;
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.Location = new System.Drawing.Point(132, 19);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.Size = new System.Drawing.Size(99, 20);
            this.TxtItemCode.TabIndex = 215;
            this.TxtItemCode.TextChanged += new System.EventHandler(this.TxtItemCode_TextChanged);
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // LblFG
            // 
            this.LblFG.AutoSize = true;
            this.LblFG.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblFG.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblFG.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFG.ForeColor = System.Drawing.Color.Black;
            this.LblFG.Location = new System.Drawing.Point(69, 20);
            this.LblFG.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFG.Name = "LblFG";
            this.LblFG.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblFG.Size = new System.Drawing.Size(56, 15);
            this.LblFG.TabIndex = 214;
            this.LblFG.Text = "FG Item :";
            // 
            // FlxProEntryReport
            // 
            this.FlxProEntryReport.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlxProEntryReport.AllowEditing = false;
            this.FlxProEntryReport.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.FlxProEntryReport.BackColor = System.Drawing.Color.White;
            this.FlxProEntryReport.ColumnInfo = resources.GetString("FlxProEntryReport.ColumnInfo");
            this.FlxProEntryReport.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxProEntryReport.ForeColor = System.Drawing.Color.Black;
            this.FlxProEntryReport.Location = new System.Drawing.Point(3, 107);
            this.FlxProEntryReport.Name = "FlxProEntryReport";
            this.FlxProEntryReport.Rows.DefaultSize = 20;
            this.FlxProEntryReport.Size = new System.Drawing.Size(1228, 352);
            this.FlxProEntryReport.StyleInfo = resources.GetString("FlxProEntryReport.StyleInfo");
            this.FlxProEntryReport.TabIndex = 2;
            // 
            // FrmProductionEntryReports
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1237, 465);
            this.Controls.Add(this.FlxProEntryReport);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProductionEntryReports";
            this.Text = "Production Entry";
            this.Load += new System.EventHandler(this.FrmProductionEntryReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxProEntryReport)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        public System.Windows.Forms.Label LblFG;
        private System.Windows.Forms.TextBox TxtOpName;
        private System.Windows.Forms.TextBox TxtOpCode;
        public System.Windows.Forms.Label LblOperator;
        private System.Windows.Forms.TextBox TxtMacName;
        private System.Windows.Forms.TextBox TxtMacCode;
        public System.Windows.Forms.Label LblMac;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox TxtItemCode;
        public System.Windows.Forms.Label LblRetItemCode;
        private System.Windows.Forms.TextBox TxtRetName;
        private System.Windows.Forms.TextBox TxtRetCode;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label Lblhp1;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxProEntryReport;
    }
}