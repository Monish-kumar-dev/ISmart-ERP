namespace SWOT_MFG
{
    partial class FrmEmployeeMarksDetails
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmEmployeeMarksDetails));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label3 = new System.Windows.Forms.Label();
            this.lblskilhlp = new System.Windows.Forms.Label();
            this.BtnAction = new System.Windows.Forms.Button();
            this.txtbatchno = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtProgramName = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.FlxExam = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.Flxdetails = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.groupBox3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxExam)).BeginInit();
            this.groupBox4.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Flxdetails)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.groupBox4);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.lblskilhlp);
            this.groupBox1.Controls.Add(this.BtnAction);
            this.groupBox1.Controls.Add(this.txtbatchno);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtProgramName);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1017, 108);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(338, 44);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(51, 14);
            this.label3.TabIndex = 19813;
            this.label3.Text = "Press F1";
            // 
            // lblskilhlp
            // 
            this.lblskilhlp.AutoSize = true;
            this.lblskilhlp.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblskilhlp.ForeColor = System.Drawing.Color.Blue;
            this.lblskilhlp.Location = new System.Drawing.Point(339, 16);
            this.lblskilhlp.Name = "lblskilhlp";
            this.lblskilhlp.Size = new System.Drawing.Size(51, 14);
            this.lblskilhlp.TabIndex = 19812;
            this.lblskilhlp.Text = "Press F1";
            // 
            // BtnAction
            // 
            this.BtnAction.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom)));
            this.BtnAction.Image = ((System.Drawing.Image)(resources.GetObject("BtnAction.Image")));
            this.BtnAction.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnAction.Location = new System.Drawing.Point(500, 19);
            this.BtnAction.Name = "BtnAction";
            this.BtnAction.Size = new System.Drawing.Size(67, 28);
            this.BtnAction.TabIndex = 6830;
            this.BtnAction.Text = "Action";
            this.BtnAction.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnAction.UseVisualStyleBackColor = true;
            this.BtnAction.Click += new System.EventHandler(this.BtnAction_Click);
            // 
            // txtbatchno
            // 
            this.txtbatchno.Location = new System.Drawing.Point(93, 41);
            this.txtbatchno.Name = "txtbatchno";
            this.txtbatchno.Size = new System.Drawing.Size(242, 20);
            this.txtbatchno.TabIndex = 3;
            this.txtbatchno.DoubleClick += new System.EventHandler(this.txtbatchno_DoubleClick);
            this.txtbatchno.Enter += new System.EventHandler(this.txtbatchno_Enter);
            this.txtbatchno.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtbatchno_KeyDown);
            this.txtbatchno.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtbatchno_KeyPress);
            this.txtbatchno.Leave += new System.EventHandler(this.txtbatchno_Leave);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(32, 44);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(58, 13);
            this.label2.TabIndex = 2;
            this.label2.Text = "Batch No :";
            // 
            // TxtProgramName
            // 
            this.TxtProgramName.Location = new System.Drawing.Point(93, 13);
            this.TxtProgramName.Name = "TxtProgramName";
            this.TxtProgramName.Size = new System.Drawing.Size(242, 20);
            this.TxtProgramName.TabIndex = 1;
            this.TxtProgramName.DoubleClick += new System.EventHandler(this.TxtProgramName_DoubleClick);
            this.TxtProgramName.Enter += new System.EventHandler(this.TxtProgramName_Enter);
            this.TxtProgramName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProgramName_KeyDown);
            this.TxtProgramName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProgramName_KeyPress);
            this.TxtProgramName.Leave += new System.EventHandler(this.TxtProgramName_Leave);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(7, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(83, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "Program Name :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Controls.Add(this.BtnCancel);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.groupBox2.Location = new System.Drawing.Point(0, 482);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1017, 50);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom)));
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(429, 10);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 31;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom)));
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(512, 10);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 32;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.FlxExam);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox3.Location = new System.Drawing.Point(0, 108);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(1017, 374);
            this.groupBox3.TabIndex = 2;
            this.groupBox3.TabStop = false;
            // 
            // FlxExam
            // 
            this.FlxExam.BackColor = System.Drawing.Color.LavenderBlush;
            this.FlxExam.BackColorAlternate = System.Drawing.Color.MintCream;
            this.FlxExam.BackColorBkg = System.Drawing.Color.WhiteSmoke;
            this.FlxExam.BackColorFixed = System.Drawing.Color.NavajoWhite;
            this.FlxExam.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxExam.Cols = 1;
            this.FlxExam.ColumnInfo = "1,0,0,0,0,100,Columns:0{AllowSorting:False;AllowDragging:False;AllowEditing:False" +
    ";Style:\"Margins:1, 0, 0, 0;TextEffect:Flat;TextDirection:Normal;Trimming:Ellipsi" +
    "sCharacter;WordWrap:True;\";}\t";
            this.FlxExam.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxExam.Ellipsis = C1.Win.C1FlexGrid.Classic.EllipsisSettings.flexEllipsisEnd;
            this.FlxExam.FixedCols = 0;
            this.FlxExam.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxExam.ForeColorSel = System.Drawing.SystemColors.InactiveBorder;
            this.FlxExam.GridColor = System.Drawing.Color.Navy;
            this.FlxExam.GridColorFixed = System.Drawing.Color.MidnightBlue;
            this.FlxExam.GridLinesFixed = C1.Win.C1FlexGrid.Classic.GridStyleSettings.flexGridFlat;
            this.FlxExam.Location = new System.Drawing.Point(3, 16);
            this.FlxExam.MergeCells = C1.Win.C1FlexGrid.Classic.MergeSettings.flexMergeFree;
            this.FlxExam.Name = "FlxExam";
            this.FlxExam.NodeClosedPicture = null;
            this.FlxExam.NodeOpenPicture = null;
            this.FlxExam.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.FlxExam.OutlineCol = -1;
            this.FlxExam.RowHeightMin = 30;
            this.FlxExam.Rows = 1;
            this.FlxExam.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.FlxExam.SelectionMode = C1.Win.C1FlexGrid.Classic.SelModeSettings.flexSelectionByRow;
            this.FlxExam.ShowButtons = C1.Win.C1FlexGrid.ShowButtonsEnum.Always;
            this.FlxExam.ShowCellLabels = true;
            this.FlxExam.ShowCursor = true;
            this.FlxExam.ShowSortPosition = C1.Win.C1FlexGrid.ShowSortPositionEnum.Top;
            this.FlxExam.ShowThemedHeaders = C1.Win.C1FlexGrid.ShowThemedHeadersEnum.SelectedOnly;
            this.FlxExam.Size = new System.Drawing.Size(1011, 355);
            this.FlxExam.StyleInfo = resources.GetString("FlxExam.StyleInfo");
            this.FlxExam.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxExam.TabBehavior = C1.Win.C1FlexGrid.Classic.TabBehaviorSettings.flexTabCells;
            this.FlxExam.TabIndex = 9;
            this.FlxExam.Tree.LineColor = System.Drawing.Color.Aqua;
            this.FlxExam.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.FlxExam.TreeColor = System.Drawing.Color.Aqua;
            this.FlxExam.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.Office2007Black;
            this.FlxExam.WordWrap = true;
            // 
            // groupBox4
            // 
            this.groupBox4.Controls.Add(this.Flxdetails);
            this.groupBox4.Dock = System.Windows.Forms.DockStyle.Right;
            this.groupBox4.Location = new System.Drawing.Point(766, 16);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(248, 89);
            this.groupBox4.TabIndex = 19814;
            this.groupBox4.TabStop = false;
            // 
            // Flxdetails
            // 
            this.Flxdetails.BackColor = System.Drawing.Color.DarkGray;
            this.Flxdetails.BackColorAlternate = System.Drawing.Color.LightGray;
            this.Flxdetails.BackColorSel = System.Drawing.Color.Navy;
            this.Flxdetails.Cols = 3;
            this.Flxdetails.ColumnInfo = "3,1,0,0,0,95,Columns:";
            this.Flxdetails.Dock = System.Windows.Forms.DockStyle.Fill;
            this.Flxdetails.ForeColorSel = System.Drawing.Color.White;
            this.Flxdetails.GridColor = System.Drawing.Color.Black;
            this.Flxdetails.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.Flxdetails.Location = new System.Drawing.Point(3, 16);
            this.Flxdetails.Name = "Flxdetails";
            this.Flxdetails.NodeClosedPicture = null;
            this.Flxdetails.NodeOpenPicture = null;
            this.Flxdetails.OutlineCol = -1;
            this.Flxdetails.Size = new System.Drawing.Size(242, 70);
            this.Flxdetails.StyleInfo = resources.GetString("Flxdetails.StyleInfo");
            this.Flxdetails.TabIndex = 0;
            this.Flxdetails.TreeColor = System.Drawing.Color.DarkGray;
            this.Flxdetails.Click += new System.EventHandler(this.c1FlexGridClassic1_Click);
            // 
            // FrmEmployeeMarksDetails
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1017, 532);
            this.Controls.Add(this.groupBox3);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmEmployeeMarksDetails";
            this.Text = "Employee Marks Details";
            this.Load += new System.EventHandler(this.FrmEmployeeMarksDetails_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxExam)).EndInit();
            this.groupBox4.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.Flxdetails)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox txtbatchno;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtProgramName;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnAction;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxExam;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label lblskilhlp;
        private System.Windows.Forms.GroupBox groupBox4;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic Flxdetails;
    }
}